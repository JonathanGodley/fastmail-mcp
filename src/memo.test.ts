// Fastmail memos (#266): the shared lookup, the read path's `memo`/`memoUnresolved`, and
// set_email_memo's set, replace and clear. Everything runs against an in-memory JMAP account.

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { attachMemos, memoCallState, setEmailMemo, wantsMemo } from './memo.js';
import type { MemoAccess } from './memo.js';
import { simplifyEmail } from './email-formatter.js';
import { projectEmail } from './field-projection.js';

const INBOX = 'mb-inbox';
const MEMOS = 'mb-memos';
const ME = 'me@example.com';

interface Failures {
  lookup?: boolean;
  bodies?: boolean;
  /** The body request throws, as a network failure does. */
  bodiesThrow?: boolean;
  /** Ids the body request leaves out of its answer. */
  bodiesOmit?: string[];
  /** Thread/get answers every thread as notFound. */
  threadNotFound?: boolean;
  /** Email/set calls (counted from 0) answered with no methodResponses at all. */
  setEmpty?: number[];
  /** The session's maxObjectsInGet; an Email/get over it is refused as Cyrus refuses it. */
  maxObjectsInGet?: number;
  /** A maxObjectsInGet the session reports but the fake does not enforce. */
  reportMax?: number;
  noMemosMailbox?: boolean;
  /** Email/set calls (counted from 0) answered with a method-level error. */
  setError?: number[];
  /** Email/set calls (counted from 0) whose request throws, as a network failure does. */
  setThrows?: number[];
  notCreated?: boolean;
  /** The create appears in neither `created` nor `notCreated`. */
  silentCreate?: boolean;
  notUpdated?: boolean;
  notDestroyed?: string[];
}

/** An in-memory JMAP account answering the calls the memo code makes. */
function account(emails: any[], fail: Failures = {}) {
  const store = new Map<string, any>(emails.map(e => [e.id, structuredClone(e)]));
  const calls: any[][] = [];
  let created = 0;
  let sets = 0;
  const access: MemoAccess = {
    accountId: 'acct',
    username: ME,
    ...(fail.maxObjectsInGet ? { maxObjectsInGet: fail.maxObjectsInGet } : {}),
    ...('reportMax' in fail ? { maxObjectsInGet: fail.reportMax } : {}),
    async call(methodCalls) {
      calls.push(methodCalls);
      if (methodCalls.some(([n, a]) => n === 'Email/get' && a.fetchTextBodyValues) && fail.bodiesThrow) throw new Error('JMAP request failed: Bad Gateway');
      if (methodCalls.some(([n]) => n === 'Email/set') && fail.setEmpty?.includes(sets)) { sets++; return []; }
      const out: any[] = [];
      let threadList: any[] = [];
      for (const [name, args, tag] of methodCalls) {
        if (name === 'Mailbox/get') {
          const list = [{ id: INBOX, role: 'inbox' }, ...(fail.noMemosMailbox ? [] : [{ id: MEMOS, role: 'memos' }])];
          out.push([name, { list }, tag]);
        } else if (name === 'Thread/get') {
          if (fail.lookup) { out.push(['error', { type: 'requestTooLarge' }, tag]); continue; }
          if (fail.threadNotFound) { out.push([name, { list: [], notFound: args.ids }, tag]); continue; }
          threadList = args.ids.map((tid: string) => ({ id: tid, emailIds: [...store.values()].filter(e => e.threadId === tid).map(e => e.id) }));
          out.push([name, { list: threadList }, tag]);
        } else if (name === 'Email/get') {
          const ids: string[] = args.ids ?? threadList.flatMap(t => t.emailIds);
          if (args.fetchTextBodyValues && fail.bodies) { out.push(['error', { type: 'serverFail' }, tag]); continue; }
          if (fail.maxObjectsInGet && ids.length > fail.maxObjectsInGet) { out.push(['error', { type: 'requestTooLarge' }, tag]); continue; }
          // Only what was asked for, so a property the code forgot to request is missing here too.
          const pick = (e: any) => {
            const kept: any = { id: e.id };
            for (const key of args.properties ?? Object.keys(e)) if (key in e) kept[key] = structuredClone(e[key]);
            if (!args.fetchTextBodyValues) delete kept.bodyValues;
            return kept;
          };
          const omitted = (id: string) => !!args.fetchTextBodyValues && !!fail.bodiesOmit?.includes(id);
          const list = ids.filter(id => store.has(id) && !omitted(id)).map(id => pick(store.get(id)));
          out.push([name, { list, notFound: ids.filter(id => !store.has(id)) }, tag]);
        } else if (name === 'Email/set') {
          const n = sets++;
          if (fail.setThrows?.includes(n)) throw new Error('JMAP request failed: Bad Gateway');
          if (fail.setError?.includes(n)) { out.push(['error', { type: 'serverFail' }, tag]); continue; }
          const result: any = {};
          if (args.create) {
            result.created = {};
            result.notCreated = {};
            for (const [key, email] of Object.entries<any>(args.create)) {
              if (fail.notCreated) { result.notCreated[key] = { type: 'invalidProperties' }; continue; }
              if (fail.silentCreate) continue;
              const id = `memo-new-${++created}`;
              const target = [...store.values()].find(e => e.messageId?.includes(email.inReplyTo?.[0]));
              store.set(id, {
                id, threadId: target?.threadId ?? `t-${id}`, blobId: `b-${id}`, messageId: [`${id}@example.invalid`],
                mailboxIds: email.mailboxIds, keywords: email.keywords, inReplyTo: email.inReplyTo, subject: email.subject,
                from: email.from, receivedAt: `2026-12-18T0${created}:00:00Z`,
                'header:X-ME-Memo-For:asText': email['header:X-ME-Memo-For:asText'],
                'header:X-ThreadId:asText': email['header:X-ThreadId:asText'],
                bodyStructure: { partId: '1', type: 'text/plain' }, textBody: [{ partId: '1', type: 'text/plain' }],
                bodyValues: { 1: { value: email.bodyValues.b.value } },
              });
              result.created[key] = { id };
            }
          }
          if (args.update) {
            result.updated = {};
            result.notUpdated = {};
            for (const [id, patch] of Object.entries<any>(args.update)) {
              if (fail.notUpdated) { result.notUpdated[id] = { type: 'forbidden' }; continue; }
              const e = store.get(id);
              e.keywords ??= {};
              for (const [path, value] of Object.entries(patch)) {
                const kw = path.replace('keywords/', '');
                if (value === null) delete e.keywords[kw]; else e.keywords[kw] = value;
              }
              result.updated[id] = null;
            }
          }
          if (args.destroy) {
            result.destroyed = [];
            result.notDestroyed = {};
            for (const id of args.destroy) {
              if (fail.notDestroyed?.includes(id)) { result.notDestroyed[id] = { type: 'forbidden' }; continue; }
              store.delete(id);
              result.destroyed.push(id);
            }
          }
          out.push([name, result, tag]);
        } else {
          throw new Error(`unexpected ${name}`);
        }
      }
      return out;
    },
  };
  return { access, store, calls, client: { memoAccess: async () => access } };
}

const target = (over: Record<string, any> = {}) => ({
  id: 'm1', threadId: 't1', blobId: 'blob-1', messageId: ['orig@example.invalid'], subject: 'Lunch',
  mailboxIds: { [INBOX]: true }, keywords: { $seen: true, $hasmemo: true },
  from: [{ email: 'sam@example.com' }], receivedAt: '2026-12-01T00:00:00Z', ...over,
});

const memo = (id: string, text: string, over: Record<string, any> = {}) => ({
  id, threadId: 't1', blobId: `b-${id}`, messageId: [`${id}@example.invalid`], subject: 'Lunch',
  mailboxIds: { [MEMOS]: true }, keywords: { $memo: true, $seen: true, '$x-me-annot-2': true },
  inReplyTo: ['orig@example.invalid'], 'header:X-ME-Memo-For:asText': 'blob-1', receivedAt: '2026-12-02T00:00:00Z',
  bodyStructure: { partId: '1', type: 'text/plain' }, textBody: [{ partId: '1', type: 'text/plain' }],
  bodyValues: { 1: { value: text } }, ...over,
});

function parse(content: Array<{ type: string; text: string }>): any {
  assert.equal(content.length, 1);
  assert.equal(content[0].type, 'text');
  return JSON.parse(content[0].text);
}

describe('the memo read path', () => {
  it('shows the newest matching memo as memo, and nothing on a message without $hasmemo', async () => {
    const { access } = account([target(), memo('n1', 'old', { receivedAt: '2026-12-02T00:00:00Z' }), memo('n2', 'newest', { receivedAt: '2026-12-03T00:00:00Z' })]);
    const emails = [target(), target({ id: 'plain', keywords: {} })];
    await attachMemos(emails, async () => access);
    assert.equal(simplifyEmail(emails[0]).memo, 'newest');
    assert.equal(simplifyEmail(emails[1]).memo, undefined);
    assert.equal(Object.keys(emails[0]).includes('_memo'), false, 'carried as a non-enumerable field');
  });

  it('makes no request when no message carries $hasmemo', async () => {
    const { access, calls } = account([]);
    await attachMemos([target({ keywords: {} })], async () => access);
    assert.equal(calls.length, 0);
  });

  it('applies all four tests, so a copy sharing the Message-ID never shows the other copy\'s memo', async () => {
    const copy = target({ id: 'm1-sent', blobId: 'blob-2' });
    const { access } = account([target(), copy, memo('n1', 'for the first copy'), memo('n2', 'for the sent copy', { 'header:X-ME-Memo-For:asText': 'blob-2' })]);
    const emails = [target(), copy];
    await attachMemos(emails, async () => access);
    assert.equal(simplifyEmail(emails[0]).memo, 'for the first copy');
    assert.equal(simplifyEmail(emails[1]).memo, 'for the sent copy');
  });

  it('does not take a member missing $memo, outside the memos mailbox, or replying to another message', async () => {
    const decoys = [
      memo('d1', 'no keyword', { keywords: { $seen: true } }),
      memo('d2', 'wrong mailbox', { mailboxIds: { [INBOX]: true } }),
      memo('d3', 'other reply', { inReplyTo: ['other@example.invalid'] }),
    ];
    const { access } = account([target(), ...decoys]);
    const emails = [target()];
    await attachMemos(emails, async () => access);
    assert.equal(simplifyEmail(emails[0]).memoUnresolved, true);
  });

  it('marks memoUnresolved when the lookup fails, the bodies cannot be read, or there is no memos mailbox', async () => {
    for (const fail of [{ lookup: true }, { bodies: true }, { noMemosMailbox: true }] as Failures[]) {
      const { access } = account([target(), memo('n1', 'x')], fail);
      const emails = [target()];
      await attachMemos(emails, async () => access);
      const simplified = simplifyEmail(emails[0]);
      assert.equal(simplified.memoUnresolved, true, JSON.stringify(fail));
      assert.equal(simplified.memo, undefined);
    }
    const emails = [target()];
    await attachMemos(emails, async () => { throw new Error('offline'); });
    assert.equal(simplifyEmail(emails[0]).memoUnresolved, true);
  });

  it('needs a blobId on the message and an X-ME-Memo-For on the memo: two absent values do not match', async () => {
    const { access } = account([target({ blobId: undefined }), memo('n1', 'x', { 'header:X-ME-Memo-For:asText': undefined })]);
    const emails = [target({ blobId: undefined })];
    await attachMemos(emails, async () => access);
    assert.equal(simplifyEmail(emails[0]).memoUnresolved, true);
    const blank = account([target({ blobId: '' }), memo('n1', 'x', { 'header:X-ME-Memo-For:asText': ' ' })]);
    const blankTarget = [target({ blobId: '' })];
    await attachMemos(blankTarget, async () => blank.access);
    assert.equal(simplifyEmail(blankTarget[0]).memoUnresolved, true, 'two blank values do not match');
    const padded = account([target(), memo('n1', 'padded header', { 'header:X-ME-Memo-For:asText': ' blob-1 ' })]);
    const again = [target()];
    await attachMemos(again, async () => padded.access);
    assert.equal(simplifyEmail(again[0]).memo, 'padded header');
  });

  it('makes one lookup for a whole page, fetches no body in it, then fetches only each newest memo\'s body', async () => {
    const second = target({ id: 'm2', threadId: 't2', blobId: 'blob-2', messageId: ['two@example.invalid'] });
    const { access, calls } = account([
      target(), second,
      memo('n1', 'older', { receivedAt: '2026-12-02T00:00:00Z' }), memo('n2', 'newer', { receivedAt: '2026-12-04T00:00:00Z' }),
      memo('n3', 'for two', { threadId: 't2', inReplyTo: ['two@example.invalid'], 'header:X-ME-Memo-For:asText': 'blob-2' }),
    ]);
    await attachMemos([target(), second], async () => access);
    // The threads, their members (one request under the default chunk), then the bodies.
    assert.equal(calls.length, 3);
    const [threads, members, bodies] = calls;
    assert.deepEqual(threads.find(c => c[0] === 'Thread/get')[1].ids.sort(), ['t1', 't2']);
    assert.ok([...threads, ...members].every(c => !c[1].fetchTextBodyValues), 'the lookup fetches no body');
    assert.deepEqual([...bodies[0][1].ids].sort(), ['n2', 'n3']);
  });

  it('asks for a lookup only when a projection names a memo field', () => {
    assert.equal(wantsMemo(undefined), true);
    assert.equal(wantsMemo(new Set(['subject'])), false);
    assert.equal(wantsMemo(new Set(['memo'])), true);
    assert.equal(wantsMemo(new Set(['memoUnresolved'])), true);
  });

  it('brings memoUnresolved along with a projected memo', async () => {
    const { access } = account([target()]);
    const emails = [target()];
    await attachMemos(emails, async () => access);
    assert.deepEqual(projectEmail(simplifyEmail(emails[0]), new Set(['memo'])), { memoUnresolved: true });
  });
});

describe('set_email_memo', () => {
  const newMemos = (store: Map<string, any>) => [...store.values()].filter(e => e.keywords?.$memo);

  it('sets a memo in the web client\'s shape and sets $hasmemo', async () => {
    const { store, client } = account([target({ keywords: { $seen: true } })]);
    const result = parse(await setEmailMemo({ emailId: 'm1', text: 'Call Sam back' }, client));
    assert.deepEqual(Object.keys(result), ['memoId']);
    const [written] = newMemos(store);
    assert.deepEqual(written.mailboxIds, { [MEMOS]: true });
    assert.deepEqual(written.keywords, { $memo: true, $seen: true, '$x-me-annot-2': true });
    assert.deepEqual(written.inReplyTo, ['orig@example.invalid']);
    assert.equal(written.subject, 'Lunch');
    assert.deepEqual(written.from, [{ email: ME }]);
    assert.equal(written['header:X-ME-Memo-For:asText'], 'blob-1');
    assert.equal(written['header:X-ThreadId:asText'], 't1');
    assert.equal(written.bodyValues[1].value, 'Call Sam back');
    assert.equal(store.get('m1').keywords.$hasmemo, true);
  });

  it('replaces: writes the new memo first, then destroys every old one, and echoes them', async () => {
    const { store, client, calls } = account([target(), memo('n1', 'first'), memo('n2', 'second')]);
    const result = parse(await setEmailMemo({ emailId: 'm1', text: 'third' }, client));
    assert.deepEqual(newMemos(store).map(m => m.bodyValues[1].value), ['third']);
    assert.deepEqual(result.previousMemos.map((m: any) => m.text).sort(), ['first', 'second']);
    const sets = calls.flat().filter(c => c[0] === 'Email/set');
    assert.ok(sets[0][1].create && !sets[0][1].destroy, 'the create comes first, alone');
    assert.deepEqual([...sets[1][1].destroy].sort(), ['n1', 'n2']);
  });

  it('clears: destroys the memos and removes $hasmemo, leaving $x-me-annot-2 alone', async () => {
    const { store, client } = account([target({ keywords: { $hasmemo: true, '$x-me-annot-2': true } }), memo('n1', 'gone')]);
    const result = parse(await setEmailMemo({ emailId: 'm1', text: '  ' }, client));
    assert.deepEqual(result, { previousMemos: [{ text: 'gone' }] });
    assert.equal(newMemos(store).length, 0);
    assert.deepEqual(store.get('m1').keywords, { '$x-me-annot-2': true });
  });

  it('clears a $hasmemo with no memo found, and says so; a message with neither is a no-op', async () => {
    const flagged = account([target()]);
    assert.deepEqual(parse(await setEmailMemo({ emailId: 'm1', text: '' }, flagged.client)), { noMemoFound: true });
    assert.equal(flagged.store.get('m1').keywords.$hasmemo, undefined);
    const bare = account([target({ keywords: {} })]);
    assert.deepEqual(parse(await setEmailMemo({ emailId: 'm1', text: '' }, bare.client)), { unchanged: true });
    assert.equal(bare.calls.flat().filter(c => c[0] === 'Email/set').length, 0);
  });

  it('destroys only memos of this exact copy: a copy sharing the Message-ID keeps its own', async () => {
    const copy = target({ id: 'm1-sent', blobId: 'blob-2' });
    const { store, client } = account([target(), copy, memo('n1', 'mine'), memo('n2', 'the copy\'s', { 'header:X-ME-Memo-For:asText': 'blob-2' })]);
    await setEmailMemo({ emailId: 'm1', text: '' }, client);
    assert.ok(store.has('n2'));
    assert.ok(!store.has('n1'));
  });

  it('refuses a write when the lookup fails, before anything is written', async () => {
    const { client, calls } = account([target(), memo('n1', 'kept')], { lookup: true });
    await assert.rejects(setEmailMemo({ emailId: 'm1', text: 'new' }, client), /could not look up this message's memos.*Nothing was changed/s);
    assert.equal(calls.flat().filter(c => c[0] === 'Email/set').length, 0);
  });

  it('finds a memo on a message that lacks $hasmemo: a set replaces it and a clear removes it', async () => {
    const replaced = account([target({ keywords: {} }), memo('n1', 'stray')]);
    const result = parse(await setEmailMemo({ emailId: 'm1', text: 'new' }, replaced.client));
    assert.deepEqual(result.previousMemos, [{ text: 'stray' }]);
    assert.ok(!replaced.store.has('n1'));
    const cleared = account([target({ keywords: {} }), memo('n1', 'stray')]);
    assert.deepEqual(parse(await setEmailMemo({ emailId: 'm1', text: '' }, cleared.client)), { previousMemos: [{ text: 'stray' }] });
    assert.ok(!cleared.store.has('n1'));
  });

  it('reads the body of every memo a replace destroys, not only the newest', async () => {
    const { client, calls } = account([target(), memo('n1', 'a'), memo('n2', 'b', { receivedAt: '2026-12-09T00:00:00Z' })]);
    await setEmailMemo({ emailId: 'm1', text: 'c' }, client);
    const bodyFetch = calls.flat().find(c => c[0] === 'Email/get' && c[1].fetchTextBodyValues);
    assert.deepEqual([...bodyFetch[1].ids].sort(), ['n1', 'n2']);
  });

  it('refuses a memo, a draft, a message with no Message-ID, and an account with no memos mailbox', async () => {
    const cases: Array<[any[], RegExp, Failures?]> = [
      [[memo('n1', 'x', { mailboxIds: { [INBOX]: true } })], /is itself a memo/],
      [[memo('n1', 'x', { keywords: { $seen: true } })], /is itself a memo/],
      [[target({ keywords: { $draft: true } })], /is a draft/],
      [[target({ messageId: null })], /has no Message-ID/],
      [[target()], /has no Memos mailbox/, { noMemosMailbox: true }],
    ];
    for (const [emails, pattern, fail] of cases) {
      const { client, calls } = account(emails, fail);
      await assert.rejects(setEmailMemo({ emailId: emails[0].id, text: 'note' }, client), pattern);
      assert.equal(calls.flat().filter(c => c[0] === 'Email/set').length, 0, String(pattern));
    }
  });

  it('refuses a set when the session username is absent or not a bare address', async () => {
    for (const username of [undefined, 'Me <me@example.com>', 'not-an-address']) {
      const { access, calls } = account([target()]);
      access.username = username;
      await assert.rejects(setEmailMemo({ emailId: 'm1', text: 'note' }, { memoAccess: async () => access }), /username/);
      assert.equal(calls.length, 0);
    }
  });

  it('refuses a missing emailId, a text that is not a string, and an unknown message', async () => {
    const { client, calls } = account([target()]);
    await assert.rejects(setEmailMemo({ text: 'x' }, client), /emailId is required/);
    for (const text of [undefined, null, 42]) {
      await assert.rejects(setEmailMemo({ emailId: 'm1', text }, client), /text is required/);
    }
    assert.equal(calls.length, 0);
    await assert.rejects(setEmailMemo({ emailId: 'nope', text: 'x' }, client), /not found/);
  });

  it('reports a method-level failure of each write and the state it leaves', async () => {
    const create = account([target(), memo('n1', 'kept')], { setError: [0] });
    assert.match(parse(await setEmailMemo({ emailId: 'm1', text: 'new' }, create.client)).failed, /refused the memo.*Nothing was changed/);
    assert.ok(create.store.has('n1'));
    const destroy = account([target(), memo('n1', 'kept')], { setError: [1] });
    const replaced = parse(await setEmailMemo({ emailId: 'm1', text: 'new' }, destroy.client));
    assert.ok(replaced.memoId);
    assert.match(replaced.failed, /refused to remove the old one.*has 2 memos/);
    const clear = account([target(), memo('n1', 'kept')], { setError: [0] });
    assert.match(parse(await setEmailMemo({ emailId: 'm1', text: '' }, clear.client)).failed, /refused the clear.*Nothing was changed/);
    assert.ok(clear.store.has('n1'));
  });

  it('says the outcome is unknown when a write gets no answer, and keeps the new memo\'s id after a create', async () => {
    const create = account([target(), memo('n1', 'kept')], { setThrows: [0] });
    assert.match(parse(await setEmailMemo({ emailId: 'm1', text: 'new' }, create.client)).failed, /write the memo got no usable answer.*no old memo was removed/);
    assert.ok(create.store.has('n1'));
    const destroy = account([target(), memo('n1', 'kept')], { setThrows: [1] });
    const replaced = parse(await setEmailMemo({ emailId: 'm1', text: 'new' }, destroy.client));
    assert.ok(replaced.memoId);
    assert.match(replaced.failed, /new memo was written.*may have 2 memos/);
    const clear = account([target(), memo('n1', 'kept')], { setThrows: [0] });
    assert.match(parse(await setEmailMemo({ emailId: 'm1', text: '' }, clear.client)).failed, /clear the memo got no usable answer/);
  });

  it('never destroys a member that fails one of the four tests', async () => {
    const decoys = [
      memo('d1', 'no keyword', { keywords: { $seen: true } }),
      memo('d2', 'wrong mailbox', { mailboxIds: { [INBOX]: true } }),
      memo('d3', 'other reply', { inReplyTo: ['other@example.invalid'] }),
      memo('d4', 'other copy', { 'header:X-ME-Memo-For:asText': 'blob-9' }),
    ];
    const { store, client } = account([target(), ...decoys]);
    assert.deepEqual(parse(await setEmailMemo({ emailId: 'm1', text: '' }, client)), { noMemoFound: true });
    for (const d of decoys) assert.ok(store.has(d.id), d.id);
  });

  it('treats a create the server neither confirmed nor refused as not created, and destroys nothing', async () => {
    const { store, client } = account([target(), memo('n1', 'kept')], { silentCreate: true });
    const result = parse(await setEmailMemo({ emailId: 'm1', text: 'new' }, client));
    assert.match(result.failed, /not created/);
    assert.equal(result.memoId, undefined);
    assert.ok(store.has('n1'));
  });

  it('reports a clear whose destroy was partly refused, echoing only what went', async () => {
    const { client } = account([target(), memo('n1', 'went'), memo('n2', 'stayed')], { notDestroyed: ['n2'] });
    const result = parse(await setEmailMemo({ emailId: 'm1', text: '' }, client));
    assert.deepEqual(result.previousMemos, [{ text: 'went' }]);
    assert.match(result.failed, /1 memo was not removed/);
  });

  it('reports a failed create without destroying anything', async () => {
    const { store, client } = account([target(), memo('n1', 'kept')], { notCreated: true });
    const result = parse(await setEmailMemo({ emailId: 'm1', text: 'new' }, client));
    assert.match(result.failed, /not created/);
    assert.ok(store.has('n1'));
  });

  it('reports an old memo the destroy did not remove, and echoes only what went', async () => {
    const { store, client } = account([target(), memo('n1', 'went'), memo('n2', 'stayed')], { notDestroyed: ['n2'] });
    const result = parse(await setEmailMemo({ emailId: 'm1', text: 'new' }, client));
    assert.deepEqual(result.previousMemos, [{ text: 'went' }]);
    assert.match(result.failed, /1 old memo was not removed/);
    assert.ok(store.has('n2'));
  });

  it('reports a $hasmemo update the server refused', async () => {
    const { client } = account([target({ keywords: {} })], { notUpdated: true });
    const result = parse(await setEmailMemo({ emailId: 'm1', text: 'new' }, client));
    assert.match(result.failed, /\$hasmemo/);
    assert.ok(result.memoId);
  });

  it('refuses to remove a memo whose text the server left out, or filed under another part', async () => {
    for (const bodyValues of [{}, { 2: { value: 'elsewhere' } }]) {
      for (const text of ['', 'new']) {
        const { store, client, calls } = account([target(), memo('n1', 'x', { bodyValues })]);
        await assert.rejects(setEmailMemo({ emailId: 'm1', text }, client), /could not look up this message's memos.*Nothing was changed/s);
        assert.ok(store.has('n1'), JSON.stringify({ bodyValues, text }));
        assert.equal(calls.flat().filter(c => c[0] === 'Email/set').length, 0);
      }
    }
  });
});

describe('set_email_memo never destroys a memo it cannot echo exactly', () => {
  const setCount = (calls: any[][]) => calls.flat().filter(c => c[0] === 'Email/set').length;

  it('refuses a clear or a replace when the memo bodies cannot be fetched, and writes nothing', async () => {
    for (const fail of [{ bodies: true }, { bodiesThrow: true }, { bodiesOmit: ['n1'] }] as Failures[]) {
      for (const text of ['', 'new']) {
        const { store, client, calls } = account([target(), memo('n1', 'kept')], fail);
        await assert.rejects(setEmailMemo({ emailId: 'm1', text }, client), /could not look up this message's memos.*Nothing was changed/s);
        assert.ok(store.has('n1'), JSON.stringify({ fail, text }));
        assert.equal(setCount(calls), 0);
      }
    }
  });

  it('refuses to remove a memo that is also filed in another mailbox', async () => {
    for (const text of ['', 'new']) {
      const { store, client, calls } = account([target(), memo('n1', 'kept', { mailboxIds: { [MEMOS]: true, [INBOX]: true } })]);
      await assert.rejects(setEmailMemo({ emailId: 'm1', text }, client), /also filed in another mailbox.*Nothing was changed/s);
      assert.ok(store.has('n1'));
      assert.equal(setCount(calls), 0);
    }
  });

  it('refuses to remove a memo that is not a single text/plain part', async () => {
    const shapes = [
      { bodyStructure: { type: 'multipart/mixed', subParts: [{ partId: '1', type: 'text/plain' }, { partId: '2', type: 'image/png' }] } },
      { bodyStructure: { partId: '1', type: 'text/html' } },
    ];
    for (const shape of shapes) {
      for (const text of ['', 'new']) {
        const { store, client, calls } = account([target(), memo('n1', 'kept', shape)]);
        await assert.rejects(setEmailMemo({ emailId: 'm1', text }, client), /not a single text\/plain part.*Nothing was changed/s);
        assert.ok(store.has('n1'));
        assert.equal(setCount(calls), 0);
      }
    }
  });

  it('refuses to remove a memo whose text came back truncated or with an encoding problem', async () => {
    for (const flag of ['isTruncated', 'isEncodingProblem']) {
      const { store, client } = account([target(), memo('n1', 'x', { bodyValues: { 1: { value: 'kept', [flag]: true } } })]);
      await assert.rejects(setEmailMemo({ emailId: 'm1', text: '' }, client), /not exactly as stored.*Nothing was changed/s, flag);
      assert.ok(store.has('n1'));
    }
  });

  it('refuses when the target is missing from its own thread, or has no thread', async () => {
    const cases: Array<[any, Failures]> = [[target(), { threadNotFound: true }], [target({ threadId: undefined }), {}]];
    for (const [t, fail] of cases) {
      for (const text of ['', 'new']) {
        const { store, client, calls } = account([t, memo('n1', 'kept')], fail);
        await assert.rejects(setEmailMemo({ emailId: 'm1', text }, client), /could not look up this message's memos.*Nothing was changed/s);
        assert.ok(store.has('n1'));
        assert.equal(setCount(calls), 0);
      }
    }
  });

  it('reads the target once, and refuses with "Nothing was changed" when that read fails', async () => {
    const { client, calls } = account([target(), memo('n1', 'old')]);
    await setEmailMemo({ emailId: 'm1', text: 'new' }, client);
    assert.equal(calls.flat().filter(c => c[0] === 'Email/get' && c[1].ids?.[0] === 'm1').length, 1);
    const broken = account([target()]);
    broken.access.call = async () => { throw new Error('JMAP request failed: Bad Gateway'); };
    await assert.rejects(setEmailMemo({ emailId: 'm1', text: 'new' }, broken.client), /Nothing was changed/);
  });

  it('touches $hasmemo on a clear only when the message carries it', async () => {
    const { calls, client } = account([target({ keywords: {} }), memo('n1', 'stray')], { notUpdated: true });
    const result = parse(await setEmailMemo({ emailId: 'm1', text: '' }, client));
    const clear = calls.flat().find(c => c[0] === 'Email/set')[1];
    assert.equal(clear.update, undefined);
    assert.deepEqual(result, { previousMemos: [{ text: 'stray' }] });
  });

  it('returns what an unanswered remove tried to remove, as possibly removed', async () => {
    const clear = account([target(), memo('n1', 'kept')], { setThrows: [0] });
    assert.deepEqual(parse(await setEmailMemo({ emailId: 'm1', text: '' }, clear.client)).possiblyRemovedMemos, [{ text: 'kept' }]);
    const replace = account([target(), memo('n1', 'kept')], { setThrows: [1] });
    assert.deepEqual(parse(await setEmailMemo({ emailId: 'm1', text: 'new' }, replace.client)).possiblyRemovedMemos, [{ text: 'kept' }]);
  });

  it('treats an answer with no methodResponses as an unknown outcome', async () => {
    const { client } = account([target(), memo('n1', 'kept')], { setEmpty: [0] });
    const { failed } = parse(await setEmailMemo({ emailId: 'm1', text: 'new' }, client));
    assert.match(failed, /no usable answer/);
    assert.doesNotMatch(failed, /Nothing was changed/);
  });

  it('refuses text made only of invisible characters, rather than writing a blank memo', async () => {
    const { store, client, calls } = account([target(), memo('n1', 'real')]);
    await assert.rejects(setEmailMemo({ emailId: 'm1', text: '\u200b\u2060' }, client), /no visible text/);
    assert.ok(store.has('n1'));
    assert.equal(calls.length, 0);
  });
});

describe('the memo read path, round 1', () => {
  it('finds a memo in a thread longer than maxObjectsInGet', async () => {
    const filler = Array.from({ length: 50 }, (_, i) => ({ id: `f${i}`, threadId: 't1', keywords: {}, mailboxIds: { [INBOX]: true } }));
    const { access } = account([target(), ...filler, memo('n1', 'found')], { maxObjectsInGet: 20 });
    const emails = [target()];
    await attachMemos(emails, async () => access);
    assert.equal(simplifyEmail(emails[0]).memo, 'found');
  });

  it('marks text the server truncated or could not decode, as a body is marked', async () => {
    const { access } = account([target(), memo('n1', 'x', { bodyValues: { 1: { value: 'cut', isTruncated: true, isEncodingProblem: true } } })]);
    const emails = [target()];
    await attachMemos(emails, async () => access);
    assert.equal(simplifyEmail(emails[0]).memo, 'cut\n[body truncated]\n[encoding issues detected]');
  });

  it('reads memoUnresolved when the target is missing from its own thread', async () => {
    const { access } = account([target(), memo('n1', 'x')], { threadNotFound: true });
    const emails = [target()];
    await attachMemos(emails, async () => access);
    assert.equal(simplifyEmail(emails[0]).memoUnresolved, true);
  });

  it('reads memoUnresolved for a memo whose text the server left out', async () => {
    const { access } = account([target(), memo('n1', 'x', { bodyValues: {} })]);
    const emails = [target()];
    await attachMemos(emails, async () => access);
    const simplified = simplifyEmail(emails[0]);
    assert.equal(simplified.memoUnresolved, true);
    assert.equal('memo' in simplified, false);
  });

  it('omits an empty memo', async () => {
    const { access } = account([target(), memo('n1', '')]);
    const emails = [target()];
    await attachMemos(emails, async () => access);
    const simplified = simplifyEmail(emails[0]);
    assert.equal('memo' in simplified, false);
    assert.equal('memoUnresolved' in simplified, false);
  });
});

describe('memoCallState', () => {
  it('returns the target and every memo with its text, newest first', async () => {
    const { access } = account([target(), memo('n1', 'a', { receivedAt: '2026-12-02T00:00:00Z' }), memo('n2', 'b', { receivedAt: '2026-12-05T00:00:00Z' })]);
    const { target: t, memos } = await memoCallState(access, 'm1', 'new');
    assert.equal(t.id, 'm1');
    assert.deepEqual(memos, [{ id: 'n2', text: 'b' }, { id: 'n1', text: 'a' }]);
  });
});

// Pins found by a mutation run over memo.ts: each test below fails when one condition, value or
// message in it is changed.

/** Rewrites what the account answers: `fn` gets the request number, its calls and the answer. */
function tamper(acc: ReturnType<typeof account>, fn: (request: number, methodCalls: any[], responses: any[]) => any) {
  const inner = acc.access.call.bind(acc.access);
  let n = 0;
  acc.access.call = async (methodCalls) => fn(n++, methodCalls, await inner(methodCalls));
  return acc;
}

/** Replaces the answer to every call named `method` in request `request` with `entry`. */
const answerWith = (request: number, method: string, entry: (old: any[]) => any) =>
  (n: number, methodCalls: any[], responses: any[]) => (n === request
    ? responses.map((r, i) => (methodCalls[i][0] === method ? entry(r) : r))
    : responses);

const LOOKUP = (reason: string) => `Fastmail could not look up this message's memos (${reason}). `
  + 'Nothing was changed: a lookup that failed does not show there is no memo to replace.';

describe('set_email_memo, pinned exactly', () => {
  it('sends exactly these requests for a replace', async () => {
    const { client, calls } = account([target(), memo('n1', 'old')]);
    const result = parse(await setEmailMemo({ emailId: 'm1', text: 'new' }, client));
    assert.deepEqual(result, { memoId: 'memo-new-1', previousMemos: [{ text: 'old' }] });
    const mailboxGet = ['Mailbox/get', { accountId: 'acct', properties: ['id', 'role'] }, 'mailboxes'];
    assert.deepEqual(calls, [
      [mailboxGet, ['Email/get', {
        accountId: 'acct', ids: ['m1'],
        properties: ['id', 'threadId', 'blobId', 'messageId', 'subject', 'keywords', 'mailboxIds', 'from', 'receivedAt'],
      }, 'target']],
      [mailboxGet, ['Thread/get', { accountId: 'acct', ids: ['t1'] }, 'threads']],
      [['Email/get', {
        accountId: 'acct', ids: ['n1'],
        properties: ['id', 'mailboxIds', 'keywords', 'inReplyTo', 'header:X-ME-Memo-For:asText', 'receivedAt'],
      }, 'get']],
      [['Email/get', {
        accountId: 'acct', ids: ['n1'], properties: ['id', 'bodyStructure', 'textBody', 'bodyValues'],
        bodyProperties: ['partId', 'type', 'subParts'], fetchTextBodyValues: true,
      }, 'get']],
      [['Email/set', {
        accountId: 'acct',
        create: { memo: {
          mailboxIds: { [MEMOS]: true }, keywords: { $memo: true, $seen: true, '$x-me-annot-2': true },
          from: [{ email: ME }], subject: 'Lunch', inReplyTo: ['orig@example.invalid'],
          'header:X-ME-Memo-For:asText': 'blob-1', 'header:X-ThreadId:asText': 't1',
          bodyValues: { b: { value: 'new' } }, textBody: [{ partId: 'b', type: 'text/plain' }],
        } },
        update: { m1: { 'keywords/$hasmemo': true } },
      }, 'set']],
      [['Email/set', { accountId: 'acct', destroy: ['n1'] }, 'set']],
    ]);
  });

  it('writes an empty subject for a message with none, and only usable Message-IDs as In-Reply-To', async () => {
    const { client, calls } = account([target({ subject: undefined, messageId: ['', 7, 'orig@example.invalid'] })]);
    await setEmailMemo({ emailId: 'm1', text: 'new' }, client);
    const { subject, inReplyTo } = calls.flat().find(c => c[0] === 'Email/set')[1].create.memo;
    assert.equal(subject, '');
    assert.deepEqual(inReplyTo, ['orig@example.invalid']);
  });

  it('names what failed in a lookup it could not complete', async () => {
    const error = (type: unknown) => () => ['error', type === undefined ? null : { type }, 'x'];
    const cases: Array<[string, any, string]> = [
      ['Thread/get refused', account([target(), memo('n1', 'x')], { lookup: true }), 'Thread/get: requestTooLarge'],
      ['Mailbox/get refused in the lookup', tamper(account([target()]), answerWith(1, 'Mailbox/get', error('serverFail'))), 'Mailbox/get: serverFail'],
      ['Mailbox/get refused reading the message', tamper(account([target()]), answerWith(0, 'Mailbox/get', error('serverFail'))), 'Mailbox/get: serverFail'],
      ['Email/get refused reading the message', tamper(account([target()]), answerWith(0, 'Email/get', error('serverFail'))), 'Email/get: serverFail'],
      ['the member Email/get refused', tamper(account([target(), memo('n1', 'x')]), answerWith(2, 'Email/get', error('serverFail'))), 'Email/get: serverFail'],
      ['an error with no detail', tamper(account([target()]), answerWith(1, 'Thread/get', error(undefined))), 'Thread/get: '],
      ['an answer with no arguments', tamper(account([target()]), answerWith(1, 'Thread/get', () => ['Thread/get', null, 'threads'])), 'Thread/get: no answer'],
      ['a missing answer', tamper(account([target()]), (n, _c, r) => (n === 1 ? r.slice(0, 1) : r)), 'Thread/get: no answer'],
      ['no answer at all', tamper(account([target()]), (n, _c, r) => (n === 1 ? undefined : r)), 'Mailbox/get: no answer'],
      ['a request that threw', tamper(account([target()]), (n, _c, r) => { if (n === 1) throw new Error('offline'); return r; }), 'the request failed'],
      ['the thread not holding the message', account([target(), memo('n1', 'x')], { threadNotFound: true }), "the message's thread did not come back holding it"],
      ['a memo body left out', account([target(), memo('n1', 'x')], { bodiesOmit: ['n1'] }), 'a memo body did not come back'],
      ['a text value left out', account([target(), memo('n1', 'x', { bodyValues: {} })]), "a memo's text did not come back"],
      ['no body values at all', account([target(), memo('n1', 'x', { bodyValues: undefined })]), "a memo's text did not come back"],
      ['the part the structure names left out', account([target(), memo('n1', 'x', { bodyStructure: { partId: '9', type: 'text/plain' } })]), "a memo's text did not come back"],
    ];
    for (const [label, acc, reason] of cases) {
      await assert.rejects(setEmailMemo({ emailId: 'm1', text: 'new' }, acc.client), { message: LOOKUP(reason) }, label);
    }
  });

  it('refuses a memo whose structure is missing, untyped or has parts, as not one text/plain part', async () => {
    const refusal = 'A memo on this message is not a single text/plain part, so removing it would lose what this tool cannot echo back. Nothing was changed.';
    const structures = [undefined, { partId: '1' }, { partId: '1', type: 'text/plain', subParts: [{ partId: '1', type: 'text/plain' }, { partId: '2', type: 'image/png' }] }];
    for (const bodyStructure of structures) {
      const { client } = account([target(), memo('n1', 'x', { bodyStructure })]);
      await assert.rejects(setEmailMemo({ emailId: 'm1', text: '' }, client), { message: refusal }, JSON.stringify(bodyStructure));
    }
  });

  it('reads a message with no keywords, and a memo filed under a mailbox it is not in', async () => {
    const bare = account([target({ keywords: undefined }), memo('n1', 'old')]);
    assert.deepEqual(parse(await setEmailMemo({ emailId: 'm1', text: 'new' }, bare.client)), { memoId: 'memo-new-1', previousMemos: [{ text: 'old' }] });
    const listed = account([target(), memo('n1', 'old', { mailboxIds: { [MEMOS]: true, [INBOX]: false } })]);
    assert.deepEqual(parse(await setEmailMemo({ emailId: 'm1', text: '' }, listed.client)), { previousMemos: [{ text: 'old' }] });
  });

  it('refuses a message whose only Message-ID is blank or not a string', async () => {
    for (const messageId of [[''], [7]]) {
      const { client } = account([target({ messageId })]);
      await assert.rejects(setEmailMemo({ emailId: 'm1', text: 'x' }, client), /has no Message-ID/, JSON.stringify(messageId));
    }
  });

  it('finds the message only by its own id in the answer', async () => {
    const other = tamper(account([target()]), answerWith(0, 'Email/get', ([n, a, t]) => [n, { ...a, list: [{ ...a.list[0], id: 'm2' }] }, t]));
    await assert.rejects(setEmailMemo({ emailId: 'm1', text: 'x' }, other.client), { message: 'Email with ID "m1" not found' });
    const nulls = tamper(account([target()]), answerWith(0, 'Email/get', ([n, a, t]) => [n, { ...a, list: [null] }, t]));
    await assert.rejects(setEmailMemo({ emailId: 'm1', text: 'x' }, nulls.client), { message: 'Email with ID "m1" not found' });
  });

  it('trims the id it is given, and refuses a call with no arguments', async () => {
    const { client } = account([target()]);
    assert.ok(parse(await setEmailMemo({ emailId: ' m1 ', text: 'x' }, client)).memoId);
    await assert.rejects(setEmailMemo(undefined, client), /emailId is required/);
  });

  it('refuses text that cleans to nothing but spaces, before opening the session', async () => {
    let opened = 0;
    const { access } = account([target()]);
    const client = { memoAccess: async () => { opened++; return access; } };
    await assert.rejects(setEmailMemo({ emailId: 'm1', text: ' \u200b' }, client), /no visible text/);
    await assert.rejects(setEmailMemo({ emailId: 'm1', text: '\u200b' }, client), /no visible text/);
    assert.equal(opened, 0);
  });

  it('takes as a From only a username that is one bare address, and needs none to clear', async () => {
    for (const username of [['me@example.com'], 'not me@example.com', 'me@example.com other']) {
      const { access, calls } = account([target()]);
      access.username = username as any;
      await assert.rejects(setEmailMemo({ emailId: 'm1', text: 'x' }, { memoAccess: async () => access }), /username/, JSON.stringify(username));
      assert.equal(calls.length, 0);
    }
    const { access } = account([target(), memo('n1', 'old')]);
    access.username = 'Me <me@example.com>';
    assert.deepEqual(parse(await setEmailMemo({ emailId: 'm1', text: '' }, { memoAccess: async () => access })), { previousMemos: [{ text: 'old' }] });
  });

  it('writes no remove when there is no old memo', async () => {
    const { client, calls } = account([target()]);
    assert.deepEqual(parse(await setEmailMemo({ emailId: 'm1', text: 'x' }, client)), { memoId: 'memo-new-1' });
    assert.equal(calls.flat().filter(c => c[0] === 'Email/set').length, 1);
  });

  it('words every partial failure in full', async () => {
    const two = () => [target(), memo('n1', 'a'), memo('n2', 'b')];
    const result = async (emails: any[], fail: Failures, text: string) => parse(await setEmailMemo({ emailId: 'm1', text }, account(emails, fail).client));
    const CHECK = 'Read the message with get_email to see where it stands.';
    assert.deepEqual(await result([target(), memo('n1', 'kept')], { setThrows: [0] }, ''), {
      failed: `The request to clear the memo got no usable answer, so whether anything was removed is unknown. ${CHECK}`,
      possiblyRemovedMemos: [{ text: 'kept' }],
    });
    assert.deepEqual(await result(two(), { notUpdated: true, notDestroyed: ['n1', 'n2'] }, ''), {
      failed: '2 memos were not removed. $hasmemo was not cleared, so Fastmail still marks the message as having a memo.',
    });
    assert.deepEqual(await result(two(), { setError: [1] }, 'new'), {
      memoId: 'memo-new-1',
      failed: 'The new memo was written but Fastmail refused to remove the old ones (serverFail), so the message has 3 memos.',
    });
    assert.deepEqual(await result([target(), memo('n1', 'a')], { setError: [1] }, 'new'), {
      memoId: 'memo-new-1',
      failed: 'The new memo was written but Fastmail refused to remove the old one (serverFail), so the message has 2 memos.',
    });
    assert.deepEqual(await result(two(), { setThrows: [1] }, 'new'), {
      memoId: 'memo-new-1',
      possiblyRemovedMemos: [{ text: 'a' }, { text: 'b' }],
      failed: `The new memo was written, but the request to remove the old ones got no usable answer, so the message may have 3 memos. ${CHECK}`,
    });
    assert.deepEqual(await result(two(), { notUpdated: true, notDestroyed: ['n1', 'n2'] }, 'new'), {
      memoId: 'memo-new-1',
      failed: '$hasmemo was not set, so Fastmail may not show the memo on the message. 2 old memos were not removed.',
    });
    assert.deepEqual(await result([target()], { notCreated: true }, 'new'), {
      failed: 'The memo was not created (invalidProperties), so no old memo was removed.',
    });
    assert.deepEqual(await result([target({ keywords: {} })], { notCreated: true }, 'new'), {
      failed: 'The memo was not created (invalidProperties), so no old memo was removed. $hasmemo was set on the message anyway.',
    });
    assert.deepEqual(await result([target({ keywords: {} })], { notCreated: true, notUpdated: true }, 'new'), {
      failed: 'The memo was not created (invalidProperties), so no old memo was removed.',
    });
    assert.deepEqual(await result([target()], { silentCreate: true }, 'new'), {
      failed: 'The memo was not created, so no old memo was removed.',
    });
  });

  it('reads a write answer with no created map, and no answer at all, without throwing', async () => {
    const written = tamper(account([target()]), (n, c, r) => (c[0][0] === 'Email/set' ? [['Email/set', {}, 'set']] : r));
    assert.deepEqual(parse(await setEmailMemo({ emailId: 'm1', text: 'x' }, written.client)), {
      failed: 'The memo was not created, so no old memo was removed.',
    });
    const silent = tamper(account([target()]), (_n, c, r) => (c[0][0] === 'Email/set' ? undefined : r));
    assert.match(parse(await setEmailMemo({ emailId: 'm1', text: 'x' }, silent.client)).failed, /got no usable answer/);
  });
});

describe('the memo read path, pinned exactly', () => {
  const read = async (acc: ReturnType<typeof account>, emails: any[] = [target()]) => {
    await attachMemos(emails, async () => acc.access);
    return emails.map(e => simplifyEmail(e));
  };

  it('reads past null and partial entries in every answer', async () => {
    const acc = tamper(account([target(), memo('n1', 'found')]), (n, c, r) => r.map((entry: any, i: number) => {
      const [name, args, tag] = entry;
      if (name === 'Mailbox/get') return [name, { list: [null, ...args.list] }, tag];
      if (name === 'Thread/get') return [name, { list: [null, { id: 'tx' }, ...args.list.map((t: any) => ({ ...t, emailIds: [...t.emailIds, null] }))] }, tag];
      if (name === 'Email/get' && !c[i][1].fetchTextBodyValues) {
        return [name, { list: [null, { id: 'x1' }, { id: 'x2', mailboxIds: { [MEMOS]: true } }, ...args.list] }, tag];
      }
      if (name === 'Email/get') return [name, { list: [null, ...args.list] }, tag];
      return entry;
    }));
    const [simplified] = await read(acc);
    assert.equal(simplified.memo, 'found');
    const members = acc.calls[1][0][1];
    assert.deepEqual(members.ids, ['n1'], 'a null id in the thread is not fetched');
  });

  it('finds a memos mailbox only by a string id', async () => {
    const acc = tamper(account([target(), memo('n1', 'x', { mailboxIds: { 7: true } })]),
      answerWith(0, 'Mailbox/get', ([n, , t]) => [n, { list: [{ id: 7, role: 'memos' }] }, t]));
    assert.equal((await read(acc))[0].memoUnresolved, true);
  });

  it('passes over a member that has $memo but no X-ME-Memo-For, and matches any In-Reply-To entry', async () => {
    const acc = account([
      target(), memo('n0', 'no header', { 'header:X-ME-Memo-For:asText': null, receivedAt: '2026-12-09T00:00:00Z' }),
      memo('n1', 'found', { inReplyTo: ['other@example.invalid', 'orig@example.invalid'] }),
    ]);
    assert.equal((await read(acc))[0].memo, 'found');
  });

  it('never links through a blank or non-string Message-ID', async () => {
    const t = target({ messageId: ['', 7, 'orig@example.invalid'] });
    const acc = account([t, memo('n1', 'x', { inReplyTo: ['', 7] })]);
    assert.equal((await read(acc, [t]))[0].memoUnresolved, true);
  });

  it('shows every readable text part, a line apart, past a part with no value', async () => {
    const acc = account([target(), memo('n1', 'x', {
      textBody: [null, { partId: '9' }, { partId: '1' }, { partId: '2' }], bodyValues: { 1: { value: 'a' }, 2: { value: 'b' } },
    })]);
    assert.equal((await read(acc))[0].memo, 'a\nb');
  });

  it('reads each message on its own: a null, one with no id, one listed twice, one with no memo, one whose body is lost', async () => {
    const second = target({ id: 'm2', blobId: 'blob-2', messageId: ['two@example.invalid'] });
    const third = target({ id: 'm3', blobId: 'blob-3', messageId: ['three@example.invalid'] });
    const noId = { keywords: { $hasmemo: true } };
    const first = target();
    const acc = account([first, second, third, memo('n1', 'one'),
      memo('n3', 'three', { inReplyTo: ['three@example.invalid'], 'header:X-ME-Memo-For:asText': 'blob-3' })], { bodiesOmit: ['n3'] });
    await attachMemos([null, first, first, second, third, noId], async () => acc.access);
    assert.equal(simplifyEmail(first).memo, 'one');
    assert.equal(simplifyEmail(second).memoUnresolved, true);
    assert.equal(simplifyEmail(third).memoUnresolved, true);
    assert.equal((noId as any)._memoUnresolved, undefined);
  });

  it('reads a message a second time with what it holds now', async () => {
    const email = target();
    await attachMemos([email], async () => account([target(), memo('n1', 'first')]).access);
    await attachMemos([email], async () => account([target(), memo('n1', 'second')]).access);
    assert.equal(simplifyEmail(email).memo, 'second');
  });

  it('asks Thread/get only for usable thread ids', async () => {
    const acc = account([target(), memo('n1', 'x')]);
    await read(acc, [target(), target({ id: 'm2', threadId: undefined }), target({ id: 'm3', threadId: '' }), target({ id: 'm4', threadId: 7 })]);
    assert.deepEqual(acc.calls[0][1][1].ids, ['t1']);
  });

  it('makes one request when the account has no memos mailbox', async () => {
    const acc = account([target(), memo('n1', 'x')], { noMemosMailbox: true });
    assert.equal((await read(acc))[0].memoUnresolved, true);
    assert.equal(acc.calls.length, 1);
  });

  it('chunks the member fetch by a usable maxObjectsInGet, and by 500 otherwise', async () => {
    const members = (n: number) => Array.from({ length: n }, (_, i) => ({ id: `f${i}`, threadId: 't1', keywords: {}, mailboxIds: { [INBOX]: true } }));
    const memberRequests = (acc: ReturnType<typeof account>) => acc.calls.filter(c => c[0][0] === 'Email/get' && !c[0][1].fetchTextBodyValues).length;
    for (const reportMax of [0, 2.5, -1]) {
      const acc = account([target(), ...members(29), memo('n1', 'x')], { reportMax });
      assert.equal((await read(acc))[0].memo, 'x');
      assert.equal(memberRequests(acc), 1, String(reportMax));
    }
    const fallback = account([target(), ...members(500), memo('n1', 'x')], { reportMax: 0 });
    assert.equal((await read(fallback))[0].memo, 'x');
    assert.equal(memberRequests(fallback), 2, '501 members at the fallback of 500');
    const exact = account([target(), ...members(39), memo('n1', 'x')], { reportMax: 20 });
    await read(exact);
    assert.equal(memberRequests(exact), 2);
  });
});
