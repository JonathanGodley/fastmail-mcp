import { describe, it, beforeEach } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient } from './jmap-client.js';
import { callArguments } from './testing/mock-calls.js';
import { computeExclusion } from './jmap-email-filters.js';
import {
  buildExclusionNote, excludedCountPhrase, UNCONFIRMED_COUNT_PHRASE, NOT_EXCLUDED_PHRASE,
} from './response-formatters.js';
import { stubRequests } from './testing/jmap-client-request-helpers.js';
import { makeClient, queryResponse, stubMailboxes } from './testing/jmap-client-mailbox-helpers.js';

// ---------- computeExclusion (exact role only) ----------

describe('computeExclusion', () => {
  const withRoles = [
    { id: 'mb-inbox', name: 'Inbox', role: 'inbox' },
    { id: 'mb-trash', name: 'Trash', role: 'trash' },
    { id: 'mb-junk', name: 'Spam', role: 'junk' },
    { id: 'mb-junkrules', name: 'Junk mail rules', role: null }, // must NOT be mis-hit as junk
  ];

  it('excludes trash + junk by exact role when nothing is included', () => {
    const r = computeExclusion(withRoles, {});
    assert.deepEqual([...r.excludeIds].sort(), ['mb-junk', 'mb-trash']);
    assert.deepEqual(r.excludedRoles, ['Trash', 'Spam']);
    assert.deepEqual(r.unresolvedRoles, []);
  });

  it('does NOT substring-mis-hit a custom "Junk mail rules" mailbox', () => {
    const r = computeExclusion(withRoles, {});
    assert.ok(!r.excludeIds.includes('mb-junkrules'));
  });

  it('includeTrash/includeSpam drop the respective ids', () => {
    assert.deepEqual(computeExclusion(withRoles, { includeTrash: true }).excludedRoles, ['Spam']);
    assert.deepEqual(computeExclusion(withRoles, { includeSpam: true }).excludedRoles, ['Trash']);
  });

  it('an explicit mailbox scope disables exclusion entirely', () => {
    const r = computeExclusion(withRoles, { hasExplicitScope: true });
    assert.deepEqual(r.excludeIds, []);
    assert.deepEqual(r.excludedRoles, []);
    assert.deepEqual(r.unresolvedRoles, []);
  });

  it('a role the caller already excluded is dropped from both the ids and the note roles', () => {
    const r = computeExclusion(withRoles, { callerExcludedIds: ['mb-trash'] });
    // The id would otherwise be sent twice (the caller's copy is in the union already),
    // and the role would make the note prescribe includeTrash:true — which cannot reveal
    // those messages while the caller's own exclusion still hides them.
    assert.deepEqual(r.excludeIds, ['mb-junk']);
    assert.deepEqual(r.excludedRoles, ['Spam']);
    assert.deepEqual(r.unresolvedRoles, []);
  });

  it('caller-excluding both roles leaves nothing for the default exclusion to add', () => {
    const r = computeExclusion(withRoles, { callerExcludedIds: ['mb-trash', 'mb-junk'] });
    assert.deepEqual(r.excludeIds, []);
    assert.deepEqual(r.excludedRoles, []);
    assert.deepEqual(r.unresolvedRoles, []);
  });

  it('a caller exclusion of an unrelated mailbox changes nothing', () => {
    const r = computeExclusion(withRoles, { callerExcludedIds: ['mb-inbox'] });
    assert.deepEqual([...r.excludeIds].sort(), ['mb-junk', 'mb-trash']);
    assert.deepEqual(r.excludedRoles, ['Trash', 'Spam']);
  });

  it('a missing role is flagged unresolved (fail-loud), not silently included', () => {
    const r = computeExclusion([{ id: 'mb-inbox', name: 'Inbox', role: 'inbox' }], {});
    assert.deepEqual(r.excludeIds, []);
    assert.deepEqual(r.unresolvedRoles, ['Trash', 'Spam']);
  });

  it('an empty/degraded mailbox list flags both roles unresolved', () => {
    const r = computeExclusion([], {});
    assert.deepEqual(r.unresolvedRoles, ['Trash', 'Spam']);
  });
});

// ---------- searchEmails exclusion + hidden-count semantics ----------

describe('searchEmails exclusion + count', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
    stubMailboxes(client); // DEFAULT_MAILBOXES has both trash + junk roles
  });

  it('explicit mailbox => inMailbox, no exclusion, no count query, no metadata', async () => {
    const makeReq = stubRequests(client, async () =>
      queryResponse({ ids: ['e1'], list: [{ id: 'e1' }], total: 1 }));
    const result = await client.searchEmails({ query: 'x', mailbox: 'inbox' });
    const batch = callArguments(makeReq)[0].methodCalls;
    // text + inMailbox both live in the single base FilterCondition (no keyword conds
    // => no AND-wrap).
    const filter = batch[0][1].filter;
    assert.equal(filter.text, 'x');
    assert.equal(filter.inMailbox, 'mb-inbox');
    assert.equal(filter.inMailboxOtherThan, undefined);
    assert.equal(batch.length, 2);
    assert.equal(result.exclusion, undefined);
  });

  it('explicit mailbox + includeSpam:true => inMailbox only (Spam NOT OR-d back in)', async () => {
    const makeReq = stubRequests(client, async () =>
      queryResponse({ ids: [], list: [], total: 0 }));
    await client.searchEmails({ mailbox: 'inbox', includeSpam: true });
    const filter = callArguments(makeReq)[0].methodCalls[0][1].filter;
    assert.equal(filter.inMailbox, 'mb-inbox');
    assert.equal(filter.inMailboxOtherThan, undefined);
  });

  it('isUnread:false => hasKeyword $seen; isPinned:false => notKeyword $flagged (polarity kept)', async () => {
    const makeReq = stubRequests(client, async () =>
      queryResponse({ ids: [], list: [], total: 0 }));
    await client.searchEmails({ isUnread: false, isPinned: false, includeTrash: true, includeSpam: true });
    const filter = callArguments(makeReq)[0].methodCalls[0][1].filter;
    assert.equal(filter.operator, 'AND');
    assert.ok(filter.conditions.some((c: any) => c.hasKeyword === '$seen'));
    assert.ok(filter.conditions.some((c: any) => c.notKeyword === '$flagged'));
  });

  it('isUnread:true + isPinned:true => two separate keyword conditions', async () => {
    const makeReq = stubRequests(client, async () =>
      queryResponse({ ids: [], list: [], total: 0 }));
    await client.searchEmails({ isUnread: true, isPinned: true, includeTrash: true, includeSpam: true });
    const filter = callArguments(makeReq)[0].methodCalls[0][1].filter;
    assert.equal(filter.operator, 'AND');
    assert.ok(filter.conditions.some((c: any) => c.notKeyword === '$seen'));
    assert.ok(filter.conditions.some((c: any) => c.hasKeyword === '$flagged'));
  });

  it('the four keyword flags are four separate conditions in one AND', async () => {
    const makeReq = stubRequests(client, async () =>
      queryResponse({ ids: [], list: [], total: 0 }));
    await client.searchEmails({
      isUnread: true, isPinned: false, isAnswered: false, isForwarded: true,
      includeTrash: true, includeSpam: true,
    });
    const filter = callArguments(makeReq)[0].methodCalls[0][1].filter;
    assert.equal(filter.operator, 'AND');
    assert.deepEqual(
      filter.conditions.filter((c: any) => 'hasKeyword' in c || 'notKeyword' in c),
      [{ notKeyword: '$seen' }, { notKeyword: '$flagged' }, { notKeyword: '$answered' }, { hasKeyword: '$forwarded' }],
    );
  });

  // With the default exclusion active a count query runs, and it must narrow by the same
  // flags, or the withheld count would describe a wider set than the results.
  it('the hidden-count query carries isAnswered and isForwarded too', async () => {
    const makeReq = stubRequests(client, async () =>
      queryResponse({ ids: [], list: [], total: 0, broaderTotal: 0 }));
    await client.searchEmails({ isAnswered: true, isForwarded: false });
    const batch = callArguments(makeReq)[0].methodCalls;
    assert.equal(batch.length, 3);
    const countFilter = batch[2][1].filter;
    const countConds: any[] = countFilter.operator === 'AND' ? countFilter.conditions : [countFilter];
    assert.ok(countConds.some((c) => c.hasKeyword === '$answered'), 'count query lacks isAnswered');
    assert.ok(countConds.some((c) => c.notKeyword === '$forwarded'), 'count query lacks isForwarded');
  });

  it('hidden = broaderTotal - visibleTotal', async () => {
    stubRequests(client, async () =>
      queryResponse({ ids: ['e1'], list: [{ id: 'e1' }], total: 8, broaderTotal: 11 }));
    const result = await client.searchEmails({ query: 'x' });
    assert.equal(result.exclusion?.hidden, 3);
    assert.deepEqual(result.exclusion?.excludedRoles, ['Trash', 'Spam']);
  });

  it('fires hidden>0 even when the visible result set is empty', async () => {
    stubRequests(client, async () =>
      queryResponse({ ids: [], list: [], total: 0, broaderTotal: 4 }));
    const result = await client.searchEmails({ query: 'x' });
    assert.equal(result.exclusion?.hidden, 4);
  });

  it('hidden === 0 when nothing was withheld', async () => {
    stubRequests(client, async () =>
      queryResponse({ ids: ['e1'], list: [{ id: 'e1' }], total: 5, broaderTotal: 5 }));
    const result = await client.searchEmails({ query: 'x' });
    assert.equal(result.exclusion?.hidden, 0);
  });

  it('FAIL-CLOSED: an absent count total => hidden:null (degraded), never silence', async () => {
    // Exclusion is active (so a count methodCall is in the request), but the mocked
    // response omits the count entry -> the count read throws -> hidden:null.
    stubRequests(client, async () =>
      queryResponse({ ids: ['e1'], list: [{ id: 'e1' }], total: 8 }));
    const result = await client.searchEmails({ query: 'x' });
    assert.equal(result.exclusion?.hidden, null);
  });

  it('FAIL-CLOSED: a negative hidden (bad broader total) => hidden:null', async () => {
    stubRequests(client, async () =>
      queryResponse({ ids: ['e1'], list: [{ id: 'e1' }], total: 8, broaderTotal: 0 }));
    const result = await client.searchEmails({ query: 'x' });
    assert.equal(result.exclusion?.hidden, null);
  });

  it('a missing junk/trash role surfaces in unresolvedRoles (no silent inclusion)', async () => {
    stubMailboxes(client, [{ id: 'mb-inbox', name: 'Inbox', role: 'inbox' }]);
    stubRequests(client, async () =>
      queryResponse({ ids: [], list: [], total: 0 }));
    const result = await client.searchEmails({ query: 'x' });
    assert.deepEqual(result.exclusion?.unresolvedRoles, ['Trash', 'Spam']);
    assert.deepEqual(result.exclusion?.excludedRoles, []);
  });

  it('count filter keeps the keyword conds but drops inMailboxOtherThan (differs from visible)', async () => {
    const makeReq = stubRequests(client, async () =>
      queryResponse({ ids: [], list: [], total: 0, broaderTotal: 0 }));
    await client.searchEmails({ query: 'x', excludeDrafts: true });
    const batch = callArguments(makeReq)[0].methodCalls;
    const countFilter = batch[2][1].filter;
    const flatHasDraft = countFilter.notKeyword === '$draft'
      || (countFilter.conditions || []).some((c: any) => c.notKeyword === '$draft');
    assert.ok(flatHasDraft);
    const stringified = JSON.stringify(countFilter);
    assert.ok(!stringified.includes('inMailboxOtherThan'));
  });
});

// ---------- buildExclusionNote ----------

describe('buildExclusionNote', () => {
  it('returns empty string when there is no exclusion metadata', () => {
    assert.equal(buildExclusionNote(undefined), '');
  });

  it('no note when hidden === 0 (silence is the trustworthy signal)', () => {
    assert.equal(buildExclusionNote({ hidden: 0, excludedRoles: ['Trash', 'Spam'], unresolvedRoles: [] }), '');
  });

  it('hidden > 0 produces a count note naming the folders + flags', () => {
    const note = buildExclusionNote({ hidden: 3, excludedRoles: ['Trash', 'Spam'], unresolvedRoles: [] });
    assert.match(note, /3 message\(s\) in Trash\/Spam were excluded/);
    assert.match(note, /includeTrash:true/);
    assert.match(note, /includeSpam:true/);
  });

  it('hidden === null produces a front-loaded degraded note', () => {
    const note = buildExclusionNote({ hidden: null, excludedRoles: ['Trash', 'Spam'], unresolvedRoles: [] });
    assert.match(note, /^\n\nRe-run/);
    assert.match(note, /couldn't be confirmed/);
  });

  it('an unresolved role produces a front-loaded fail-loud note', () => {
    const note = buildExclusionNote({ hidden: 0, excludedRoles: [], unresolvedRoles: ['Spam'] });
    assert.match(note, /Re-run to be sure/);
    assert.match(note, /not excluded/);
  });

  // The note's lines, after the blank-line separator every note starts with.
  const noteLines = (note: string) => {
    assert.ok(note.startsWith('\n\n'), JSON.stringify(note));
    return note.slice(2).split('\n');
  };

  it('names each excluded role with its own flag and mailbox role', () => {
    const [counted] = noteLines(buildExclusionNote({ hidden: 3, excludedRoles: ['Trash', 'Spam'], unresolvedRoles: [] }));
    assert.ok(counted.includes(`3 ${excludedCountPhrase('Trash/Spam')}`), counted);
    assert.ok(counted.includes('includeTrash:true / includeSpam:true'), counted);
    assert.ok(counted.includes('mailbox:"trash"/"junk"'), counted);

    const [unconfirmed] = noteLines(buildExclusionNote({ hidden: null, excludedRoles: ['Trash', 'Spam'], unresolvedRoles: [] }));
    assert.ok(unconfirmed.includes('includeTrash:true / includeSpam:true'), unconfirmed);
    assert.ok(unconfirmed.includes('Trash/Spam'), unconfirmed);
    assert.ok(unconfirmed.includes(UNCONFIRMED_COUNT_PHRASE), unconfirmed);
  });

  it('says nothing about exclusion when no role was excluded, even with an unknown count', () => {
    const lines = noteLines(buildExclusionNote({ hidden: null, excludedRoles: [], unresolvedRoles: ['Trash', 'Spam'] }));
    assert.equal(lines.length, 1, lines.join('\n'));
    assert.ok(lines[0].includes(NOT_EXCLUDED_PHRASE), lines[0]);
    assert.equal(lines[0].split('Trash/Spam').length - 1, 2, lines[0]);
    assert.ok(!lines[0].includes(UNCONFIRMED_COUNT_PHRASE), lines[0]);
  });

  it('puts each note on its own line', () => {
    const lines = noteLines(buildExclusionNote({ hidden: 2, excludedRoles: ['Trash'], unresolvedRoles: ['Spam'] }));
    assert.equal(lines.length, 2, lines.join('\n'));
    assert.ok(lines[0].includes(NOT_EXCLUDED_PHRASE), lines[0]);
    assert.ok(lines[1].includes(`2 ${excludedCountPhrase('Trash')}`), lines[1]);
    assert.ok(lines[1].includes('includeTrash:true (or mailbox:"trash")'), lines[1]);
  });
});
