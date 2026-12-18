// Fastmail memos (#266). A memo is a message of its own, filed in the role=memos mailbox, that
// Fastmail's clients show on the message it annotates; that message carries `$hasmemo`.
// The lookup below is the one rule both paths use to decide which messages are a message's
// memos, and so which ones a write may destroy.

import { describeUntrusted, InvalidInputError, toolJson } from './coerce.js';
import { cleanPart } from './inline-images.js';
import type { ToolContent } from './contacts-handler.js';

/** One JMAP request: method calls in, methodResponses out. Either transport can supply it. */
export interface MemoAccess {
  accountId: string;
  /** The JMAP session's `username`, the From of a memo. Only a set reads it. */
  username?: string;
  /** The session's core `maxObjectsInGet`, where the transport knows it. */
  maxObjectsInGet?: number;
  call(methodCalls: [string, any, string][]): Promise<any[]>;
}

export interface MemoClient {
  memoAccess(): Promise<MemoAccess>;
}

// One clause in each read tool's description, within its first 4,096 characters.
export const MEMO_FIELD_DESC =
  'A message with a Fastmail memo carries its text as memo, or memoUnresolved: true when it is marked as having one that could not be found or looked up; set_email_memo sets it.';

class MemoLookupError extends Error {}

function responseAt(responses: any[], index: number, method: string): any {
  const entry = responses?.[index];
  if (!Array.isArray(entry) || entry[0] === 'error' || !entry[1]) {
    const type = Array.isArray(entry) && entry[0] === 'error' ? describeUntrusted(entry[1]?.type) : 'no answer';
    throw new MemoLookupError(`${method}: ${type}`);
  }
  return entry[1];
}

// RFC 8620 section 2's suggested minimum, for a transport that does not report the limit.
const DEFAULT_MAX_OBJECTS_IN_GET = 500;

function chunks<T>(items: T[], access: MemoAccess): T[][] {
  const limit = Number.isInteger(access.maxObjectsInGet) && access.maxObjectsInGet! > 0
    ? access.maxObjectsInGet! : DEFAULT_MAX_OBJECTS_IN_GET;
  const out: T[][] = [];
  for (let i = 0; i < items.length; i += limit) out.push(items.slice(i, i + limit));
  return out;
}

/** Email/get of `ids`, a chunk per request so no request exceeds maxObjectsInGet. */
async function getEmails(access: MemoAccess, ids: string[], args: Record<string, unknown>): Promise<any[]> {
  const list: any[] = [];
  for (const chunk of chunks(ids, access)) {
    const responses = await access.call([['Email/get', { accountId: access.accountId, ids: chunk, ...args }, 'get']]);
    list.push(...(responseAt(responses, 0, 'Email/get').list ?? []));
  }
  return list;
}

const MEMBER_PROPERTIES = ['id', 'mailboxIds', 'keywords', 'inReplyTo', 'header:X-ME-Memo-For:asText', 'receivedAt'];

/**
 * All four, because each alone is shared by something that is not this message's memo. The
 * blobId test is the one that tells apart two copies of one message, such as a Sent copy and
 * a delivered copy, which share a Message-ID and a thread.
 */
function isMemoOf(member: any, target: any, memosId: string): boolean {
  const memoFor = member?.['header:X-ME-Memo-For:asText'];
  const messageIds: unknown[] = Array.isArray(target.messageId) ? target.messageId : [];
  return member?.id !== target.id
    && member?.mailboxIds?.[memosId] === true
    && member?.keywords?.$memo === true
    && typeof target.blobId === 'string' && target.blobId !== ''
    && typeof memoFor === 'string' && memoFor.trim() === target.blobId
    && Array.isArray(member.inReplyTo)
    && member.inReplyTo.some((id: unknown) => typeof id === 'string' && id !== '' && messageIds.includes(id));
}

const receivedMs = (e: any) => Date.parse(e?.receivedAt ?? '') || 0;

const memosMailboxId = (mailboxes: any[]): string | undefined =>
  mailboxes.find((m: any) => m?.role === 'memos' && typeof m.id === 'string' && m.id)?.id;

/**
 * Each target's memos, newest first, or 'failed' for a target whose thread did not come back
 * holding it: a message is always a member of its own thread, so an answer without it is a
 * failed lookup, never "no memo". Throws MemoLookupError when a request was not answered.
 */
async function findMemos(
  access: MemoAccess, targets: any[],
): Promise<{ memosId?: string; byTarget: Map<string, any[] | 'failed'> }> {
  const threadIds = [...new Set(targets.map(t => t.threadId).filter(id => typeof id === 'string' && id))];
  const responses = await access.call([
    ['Mailbox/get', { accountId: access.accountId, properties: ['id', 'role'] }, 'mailboxes'],
    ['Thread/get', { accountId: access.accountId, ids: threadIds }, 'threads'],
  ]);
  const memosId = memosMailboxId(responseAt(responses, 0, 'Mailbox/get').list ?? []);
  const threads = new Map<string, string[]>();
  for (const t of responseAt(responses, 1, 'Thread/get').list ?? []) {
    if (typeof t?.id === 'string' && Array.isArray(t.emailIds)) threads.set(t.id, t.emailIds);
  }
  const targetIds = new Set(targets.map(t => t.id));
  const memberIds = [...new Set([...threads.values()].flat())].filter(id => typeof id === 'string' && !targetIds.has(id));
  const members = memosId && memberIds.length ? await getEmails(access, memberIds, { properties: MEMBER_PROPERTIES }) : [];
  const byTarget = new Map<string, any[] | 'failed'>();
  for (const target of targets) {
    if (!threads.get(target.threadId)?.includes(target.id)) {
      byTarget.set(target.id, 'failed');
      continue;
    }
    const memos = memosId ? members.filter(m => isMemoOf(m, target, memosId)) : [];
    byTarget.set(target.id, memos.sort((a, b) => receivedMs(b) - receivedMs(a)));
  }
  return { memosId, byTarget };
}

/** What the server holds of one memo's body. */
interface MemoBody {
  /** The text as a read shows it, with the server's truncation and encoding marks. */
  shown?: string;
  /** The stored text, only when it is the memo's one text part, whole and correctly decoded. */
  exact?: string;
  /** False when the memo is anything but one text/plain part. */
  single: boolean;
  /** Its one part's value came back truncated or with an encoding problem. */
  damaged: boolean;
}

const BODY_ARGS = {
  properties: ['id', 'bodyStructure', 'textBody', 'bodyValues'],
  bodyProperties: ['partId', 'type', 'subParts'],
  fetchTextBodyValues: true,
};

/** Each memo's body; an id the server did not return is absent. */
async function memoBodies(access: MemoAccess, ids: string[]): Promise<Map<string, MemoBody>> {
  const bodies = new Map<string, MemoBody>();
  for (const email of await getEmails(access, ids, BODY_ARGS)) {
    if (typeof email?.id !== 'string') continue;
    const chunk = (p: any) => {
      const bv = email.bodyValues?.[p?.partId];
      if (typeof bv?.value !== 'string') return undefined;
      return bv.value + (bv.isTruncated ? '\n[body truncated]' : '') + (bv.isEncodingProblem ? '\n[encoding issues detected]' : '');
    };
    const shownParts = (email.textBody ?? []).map(chunk).filter((v: unknown): v is string => typeof v === 'string');
    const structure = email.bodyStructure;
    const single = !!structure && !(Array.isArray(structure.subParts) && structure.subParts.length)
      && typeof structure.type === 'string' && structure.type.toLowerCase() === 'text/plain';
    const value = single ? email.bodyValues?.[structure.partId] : undefined;
    const damaged = !!(value?.isTruncated || value?.isEncodingProblem);
    bodies.set(email.id, {
      shown: shownParts.length ? shownParts.join('\n') : undefined,
      exact: single && !damaged && typeof value?.value === 'string' ? value.value : undefined,
      single,
      damaged,
    });
  }
  return bodies;
}

const hide = (email: any, key: string, value: unknown) =>
  Object.defineProperty(email, key, { value, enumerable: false, configurable: true });

/** False when a `fields` projection names neither memo field, so the read skips the lookup. */
export function wantsMemo(fields: ReadonlySet<string> | undefined): boolean {
  return !fields || fields.has('memo') || fields.has('memoUnresolved');
}

/**
 * Attaches `_memo` (the newest memo's text) or `_memoUnresolved` to each `$hasmemo` message,
 * as non-enumerable fields simplifyEmail emits, so raw output never carries them. It never
 * throws: a memo should never cost the caller the message itself.
 */
export async function attachMemos(emails: any[], getAccess: () => Promise<MemoAccess>): Promise<void> {
  const targets = emails.filter(e => e?.keywords?.$hasmemo === true && typeof e.id === 'string');
  if (targets.length === 0) return;
  let found = new Map<string, string>();
  try {
    const access = await getAccess();
    const { byTarget } = await findMemos(access, targets);
    const newest = new Map<string, string>();
    for (const t of targets) {
      const memos = byTarget.get(t.id);
      if (Array.isArray(memos) && memos.length) newest.set(t.id, memos[0].id);
    }
    const bodies = newest.size ? await memoBodies(access, [...new Set(newest.values())]) : new Map<string, MemoBody>();
    for (const [targetId, memoId] of newest) {
      const body = bodies.get(memoId);
      // No readable text falls through to memoUnresolved; a text that is genuinely '' is kept, and omitted later.
      if (body?.shown !== undefined) found.set(targetId, body.shown);
    }
  } catch {
    found = new Map();
  }
  for (const t of targets) {
    if (found.has(t.id)) hide(t, '_memo', found.get(t.id));
    else hide(t, '_memoUnresolved', true);
  }
}

const TARGET_PROPERTIES = ['id', 'threadId', 'blobId', 'messageId', 'subject', 'keywords', 'mailboxIds', 'from', 'receivedAt'];

async function readTarget(access: MemoAccess, emailId: string): Promise<{ target: any; memosId?: string }> {
  const responses = await access.call([
    ['Mailbox/get', { accountId: access.accountId, properties: ['id', 'role'] }, 'mailboxes'],
    ['Email/get', { accountId: access.accountId, ids: [emailId], properties: TARGET_PROPERTIES }, 'target'],
  ]);
  const mailboxes = responseAt(responses, 0, 'Mailbox/get').list ?? [];
  const target = (responseAt(responses, 1, 'Email/get').list ?? []).find((e: any) => e?.id === emailId);
  if (!target) throw new InvalidInputError(`Email with ID "${describeUntrusted(emailId)}" not found`);
  return { target, memosId: memosMailboxId(mailboxes) };
}

export interface CurrentMemo { id: string; text: string }

/**
 * The target's memos, newest first, each with its exact text. Throws MemoLookupError on a
 * failed lookup, and InvalidInputError for a memo whose removal could not be echoed exactly.
 */
async function memosOf(access: MemoAccess, target: any, memosId: string | undefined): Promise<CurrentMemo[]> {
  const found = (await findMemos(access, [target])).byTarget.get(target.id);
  if (!Array.isArray(found)) throw new MemoLookupError("the message's thread did not come back holding it");
  if (found.length === 0) return [];
  const bodies = await memoBodies(access, found.map(m => m.id));
  return found.map(member => {
    const body = bodies.get(member.id);
    if (!body) throw new MemoLookupError('a memo body did not come back');
    const filed = Object.keys(member.mailboxIds ?? {}).filter(id => member.mailboxIds[id] === true);
    if (filed.length !== 1 || filed[0] !== memosId) {
      throw new InvalidInputError('A memo on this message is also filed in another mailbox, so removing it would remove it from there too. Nothing was changed.');
    }
    if (!body.single) {
      throw new InvalidInputError('A memo on this message is not a single text/plain part, so removing it would lose what this tool cannot echo back. Nothing was changed.');
    }
    if (body.damaged) {
      throw new InvalidInputError('A memo on this message came back truncated or with an encoding problem, so its text is not exactly as stored and could not be echoed back. Nothing was changed.');
    }
    // A text the server left out cannot be echoed, so it is a failed lookup, never a memo with no text.
    if (body.exact === undefined) throw new MemoLookupError("a memo's text did not come back");
    return { id: member.id, text: body.exact };
  });
}

function refuseTarget(target: any, memosId: string | undefined): void {
  if (target.keywords?.$memo === true || (memosId && target.mailboxIds?.[memosId] === true)) {
    throw new InvalidInputError('This message is itself a memo. Set the memo on the message it annotates.');
  }
  if (target.keywords?.$draft === true) {
    throw new InvalidInputError('This message is a draft. A memo cannot be set on a draft: editing the draft gives it a new Message-ID, which would cut the memo loose.');
  }
  const messageIds = Array.isArray(target.messageId) ? target.messageId.filter((id: unknown) => typeof id === 'string' && id) : [];
  if (messageIds.length === 0) {
    throw new InvalidInputError('This message has no Message-ID, so a memo could not be linked to it.');
  }
}

const lookupFailed = (err: unknown): Error => {
  if (err instanceof InvalidInputError) return err;
  const reason = err instanceof MemoLookupError ? err.message : 'the request failed';
  return new Error(`Fastmail could not look up this message's memos (${reason}). Nothing was changed: a lookup that failed does not show there is no memo to replace.`);
};

const isClear = (text: string) => text.trim() === '';

/** The refusals that need only the text and the session, raised before anything is read. */
function refuseText(text: string, access?: MemoAccess): void {
  // Judged after the cleaning the approval preview applies, so what is approved is what is written.
  if (!isClear(text) && cleanPart(text).trim() === '') {
    throw new InvalidInputError('text has no visible text. Pass "" to clear the memo.');
  }
  if (access && !isClear(text) && !(typeof access.username === 'string' && BARE_ADDRESS.test(access.username))) {
    throw new InvalidInputError(
      'The Fastmail session gave no username that is a plain email address, so a memo has no From to carry. Nothing was changed.',
    );
  }
}

function refuseMailbox(text: string, memosId: string | undefined): void {
  if (!isClear(text) && !memosId) {
    throw new InvalidInputError('This account has no Memos mailbox, so there is nowhere to put a memo. Nothing was changed.');
  }
}

/**
 * What a set_email_memo call would act on, for the approval preview: the message, and either
 * every memo the call would remove or the refusal the call would raise. A lookup that fails throws.
 */
export async function memoCallState(
  access: MemoAccess, emailId: string, text: string,
): Promise<{ target: any; memos: CurrentMemo[]; refusal?: undefined } | { target: any; refusal: string; memos?: undefined }> {
  const { target, memosId } = await readTarget(access, emailId);
  try {
    refuseText(text, access);
    refuseTarget(target, memosId);
    refuseMailbox(text, memosId);
    return { target, memos: await memosOf(access, target, memosId) };
  } catch (err) {
    if (err instanceof InvalidInputError) return { target, refusal: err.message };
    throw err;
  }
}

// One address, nothing around it: RFC 8620 lets `username` be any string.
const BARE_ADDRESS = /^[^\s@<>()",;:[\]]+@[^\s@<>()",;:[\]]+$/;

type Echo = { text: string };
const echo = (memo: CurrentMemo): Echo => ({ text: memo.text });

/**
 * One Email/set. `error` is a refusal, which changed nothing; `unknown` is a request that got
 * no usable answer, after which the write may or may not have landed.
 */
async function runSet(access: MemoAccess, args: any): Promise<{ result?: any; error?: string; unknown?: true }> {
  let responses: any[];
  try {
    responses = await access.call([['Email/set', { accountId: access.accountId, ...args }, 'set']]);
  } catch {
    return { unknown: true };
  }
  const entry = responses?.[0];
  if (!Array.isArray(entry) || !entry[1]) return { unknown: true };
  if (entry[0] === 'error') return { error: describeUntrusted(entry[1]?.type) };
  return { result: entry[1] };
}

const CHECK = 'Read the message with get_email to see where it stands.';

const plural = (n: number, one: string, many: string) => `${n} ${n === 1 ? one : many}`;

/** The memos a destroy confirmed, as echoes, and how many it did not. */
function destroyOutcome(result: any, memos: CurrentMemo[]): { previous: Echo[]; left: number } {
  const destroyed = new Set(Array.isArray(result?.destroyed) ? result.destroyed : []);
  const previous = memos.filter(m => destroyed.has(m.id)).map(echo);
  return { previous, left: memos.length - previous.length };
}

/**
 * set_email_memo: non-blank text sets or replaces the memo, blank text clears it. A replace
 * creates the new memo first and destroys the old ones only once that succeeded, so the
 * memo is never lost; the old ids come from the lookup taken before the create, so the new
 * memo is never among them. A memo is destroyed only when its removal can be echoed exactly.
 */
export async function setEmailMemo(args: any, client: MemoClient): Promise<ToolContent> {
  const emailId = typeof args?.emailId === 'string' ? args.emailId.trim() : '';
  if (!emailId) throw new InvalidInputError('emailId is required');
  if (typeof args?.text !== 'string') {
    throw new InvalidInputError('text is required: the memo to set, or "" to clear it.');
  }
  const text: string = args.text;
  const clear = isClear(text);
  refuseText(text);
  const access = await client.memoAccess();
  refuseText(text, access);
  let read: { target: any; memosId?: string };
  try {
    read = await readTarget(access, emailId);
  } catch (err) {
    throw lookupFailed(err);
  }
  const { target, memosId } = read;
  refuseTarget(target, memosId);
  refuseMailbox(text, memosId);

  let old: CurrentMemo[];
  try {
    old = await memosOf(access, target, memosId);
  } catch (err) {
    throw lookupFailed(err);
  }
  const hasFlag = target.keywords?.$hasmemo === true;
  const out: Record<string, unknown> = {};

  if (clear) {
    if (old.length === 0 && !hasFlag) return [{ type: 'text', text: toolJson({ unchanged: true }) }];
    const { result, error, unknown } = await runSet(access, {
      ...(hasFlag ? { update: { [target.id]: { 'keywords/$hasmemo': null } } } : {}),
      ...(old.length ? { destroy: old.map(m => m.id) } : {}),
    });
    if (unknown) {
      return [{ type: 'text', text: toolJson({
        failed: `The request to clear the memo got no usable answer, so whether anything was removed is unknown. ${CHECK}`,
        ...(old.length ? { possiblyRemovedMemos: old.map(echo) } : {}),
      }) }];
    }
    if (error) {
      return [{ type: 'text', text: toolJson({ failed: `Fastmail refused the clear (${error}). Nothing was changed.` }) }];
    }
    const { previous, left } = destroyOutcome(result, old);
    if (old.length === 0) out.noMemoFound = true;
    if (previous.length) out.previousMemos = previous;
    const failed: string[] = [];
    if (left) failed.push(`${plural(left, 'memo was', 'memos were')} not removed.`);
    if (hasFlag && !Object.prototype.hasOwnProperty.call(result.updated ?? {}, target.id)) {
      failed.push('$hasmemo was not cleared, so Fastmail still marks the message as having a memo.');
    }
    if (failed.length) out.failed = failed.join(' ');
    return [{ type: 'text', text: toolJson(out) }];
  }

  const memo = {
    mailboxIds: { [memosId!]: true },
    keywords: { $memo: true, $seen: true, '$x-me-annot-2': true },
    from: [{ email: access.username }],
    subject: typeof target.subject === 'string' ? target.subject : '',
    inReplyTo: target.messageId.filter((id: unknown) => typeof id === 'string' && id),
    'header:X-ME-Memo-For:asText': target.blobId,
    'header:X-ThreadId:asText': target.threadId,
    bodyValues: { b: { value: text } },
    textBody: [{ partId: 'b', type: 'text/plain' }],
  };
  const created = await runSet(access, {
    create: { memo },
    update: { [target.id]: { 'keywords/$hasmemo': true } },
  });
  if (created.unknown) {
    return [{ type: 'text', text: toolJson({ failed: `The request to write the memo got no usable answer, so whether it was written is unknown; no old memo was removed. ${CHECK}` }) }];
  }
  if (created.error) {
    return [{ type: 'text', text: toolJson({ failed: `Fastmail refused the memo (${created.error}). Nothing was changed.` }) }];
  }
  const memoId = created.result.created?.memo?.id;
  const flagSet = Object.prototype.hasOwnProperty.call(created.result.updated ?? {}, target.id);
  if (typeof memoId !== 'string') {
    const why = created.result.notCreated?.memo?.type;
    return [{ type: 'text', text: toolJson({
      failed: `The memo was not created${why ? ` (${describeUntrusted(why)})` : ''}, so no old memo was removed.` +
        (flagSet && !hasFlag ? ' $hasmemo was set on the message anyway.' : ''),
    }) }];
  }
  out.memoId = memoId;
  const failed: string[] = [];
  if (!flagSet) failed.push('$hasmemo was not set, so Fastmail may not show the memo on the message.');
  if (old.length) {
    const destroyed = await runSet(access, { destroy: old.map(m => m.id) });
    const them = old.length === 1 ? 'one' : 'ones';
    if (destroyed.unknown) {
      out.possiblyRemovedMemos = old.map(echo);
      failed.push(`The new memo was written, but the request to remove the old ${them} got no usable answer, so the message may have ${old.length + 1} memos. ${CHECK}`);
    } else if (destroyed.error) {
      failed.push(`The new memo was written but Fastmail refused to remove the old ${them} (${destroyed.error}), so the message has ${old.length + 1} memos.`);
    } else {
      const { previous, left } = destroyOutcome(destroyed.result, old);
      if (previous.length) out.previousMemos = previous;
      if (left) failed.push(`${plural(left, 'old memo was', 'old memos were')} not removed.`);
    }
  }
  if (failed.length) out.failed = failed.join(' ');
  return [{ type: 'text', text: toolJson(out) }];
}
