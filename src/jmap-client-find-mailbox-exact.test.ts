import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { buildMailboxPathMap } from './jmap-mailbox-paths.js';
import { findMailboxExact, resolveMailbox } from './jmap-mailbox-resolve.js';
import { DEFAULT_MAILBOXES, DUPLICATE_NAME_TREE, LOOPED_TREE } from './testing/jmap-client-mailbox-helpers.js';

// ---------- findMailboxExact: the shared matcher both callers inherit ----------

// Every mailbox-taking parameter and every mailboxIds entry goes through this one
// function, so its resolution order and its failure shapes are asserted directly rather
// than only through whichever tool happens to call it.

describe('findMailboxExact', () => {
  it('resolves a nested mailbox by its root-anchored path', () => {
    const match = findMailboxExact(DUPLICATE_NAME_TREE, 'Personal/Receipts');
    assert.ok(match && 'mailbox' in match);
    assert.equal(match.mailbox.id, 'mb-personal-receipts');
  });

  it('matches path segments case-insensitively', () => {
    const match = findMailboxExact(DUPLICATE_NAME_TREE, 'personal/RECEIPTS');
    assert.ok(match && 'mailbox' in match);
    assert.equal(match.mailbox.id, 'mb-personal-receipts');
  });

  it('matches an id case-sensitively, so a case-folded id is not treated as a match', () => {
    const match = findMailboxExact(DEFAULT_MAILBOXES, 'MB-INBOX');
    assert.equal(match, undefined);
  });

  it('lets a unique flat name win when no other mailbox answers to the same text', () => {
    // A top-level folder literally named "A/B", with no A > B nesting. Its own computed path
    // is "A/B" too, so the name branch and the path branch land on the SAME mailbox — nothing
    // to be ambiguous about, and the folder stays reachable by the only name its owner knows
    // it by.
    const tree = [
      { id: 'mb-literal', name: 'A/B' },
      { id: 'mb-a', name: 'A' },
    ];
    const match = findMailboxExact(tree, 'A/B');
    assert.ok(match && 'mailbox' in match);
    assert.equal(match.mailbox.id, 'mb-literal');
  });

  it('resolves a flat name containing the separator that matches nothing by path', () => {
    // Here the folder named "A/B" is nested, so its path is "X/A/B" and the input matches
    // by name only, so the name branch answers.
    const tree = [
      { id: 'mb-x', name: 'X' },
      { id: 'mb-literal', name: 'A/B', parentId: 'mb-x' },
    ];
    const match = findMailboxExact(tree, 'A/B');
    assert.ok(match && 'mailbox' in match);
    assert.equal(match.mailbox.id, 'mb-literal');
  });

  it('resolves a path that matches no flat name', () => {
    const tree = [
      { id: 'mb-a', name: 'A' },
      { id: 'mb-b', name: 'B', parentId: 'mb-a' },
    ];
    const match = findMailboxExact(tree, 'A/B');
    assert.ok(match && 'mailbox' in match);
    assert.equal(match.mailbox.id, 'mb-b');
  });

  it('reports a folder name that also reads as a path to a DIFFERENT mailbox as ambiguous', () => {
    // A folder literally named "A/B" alongside a real A > B nesting. Silently applying the
    // flat-name tie-break here files a write into the flat folder while the caller had every
    // reason to mean the nesting, and nothing in the response says a second mailbox answered
    // to the same text.
    const tree = [
      { id: 'mb-literal', name: 'A/B' },
      { id: 'mb-a', name: 'A' },
      { id: 'mb-b', name: 'B', parentId: 'mb-a' },
    ];
    const match = findMailboxExact(tree, 'A/B');
    assert.ok(match && 'ambiguous' in match);
    assert.equal(match.ambiguous, 'A/B');
    assert.equal(match.nameVsPath, true);
    // Both candidates carry the id, which is the only form that separates them, and each says
    // which mailbox it is — two renderings of the path "A/B" would be useless here.
    assert.deepEqual(match.candidates, [
      'folder named "A/B" (id: mb-literal)',
      'nested folder A > B (id: mb-b)',
    ]);
    // Every id offered resolves when pasted back.
    for (const id of ['mb-literal', 'mb-b']) {
      const again = findMailboxExact(tree, id);
      assert.ok(again && 'mailbox' in again, id);
    }
  });

  it('reports the collision the same way for a deeper nesting', () => {
    const tree = [
      { id: 'mb-literal', name: 'Archive/2026' },
      { id: 'mb-archive', name: 'Archive', role: 'archive' },
      { id: 'mb-2026', name: '2026', parentId: 'mb-archive' },
    ];
    const match = findMailboxExact(tree, 'Archive/2026');
    assert.ok(match && 'ambiguous' in match);
    assert.equal(match.nameVsPath, true);
    assert.deepEqual(match.candidates, [
      'folder named "Archive/2026" (id: mb-literal)',
      'nested folder Archive > 2026 (id: mb-2026)',
    ]);
  });

  it('reports a duplicated flat name as ambiguous, with the candidates as full paths', () => {
    const match = findMailboxExact(DUPLICATE_NAME_TREE, 'Receipts');
    assert.ok(match && 'ambiguous' in match);
    assert.equal(match.ambiguous, 'Receipts');
    assert.deepEqual(match.candidates, ['Personal/Receipts', 'Work/Receipts']);
  });

  it('reports an unwalkable parent chain rather than silently answering "not found"', () => {
    const match = findMailboxExact(LOOPED_TREE, 'A/B');
    assert.ok(match && 'unwalkable' in match);
    assert.equal(match.id, 'mb-loop-a');
  });

  it('reports an unwalkable chain when a parentId names a mailbox the account did not return', () => {
    const match = findMailboxExact([{ id: 'mb-orphan', name: 'Orphan', parentId: 'mb-gone' }], 'Gone/Orphan');
    assert.ok(match && 'unwalkable' in match);
    assert.equal(match.id, 'mb-orphan');
  });

  it('answers a healthy branch even while another branch is unwalkable', () => {
    const match = findMailboxExact([...DUPLICATE_NAME_TREE, ...LOOPED_TREE], 'Work/Receipts');
    assert.ok(match && 'mailbox' in match);
    assert.equal(match.mailbox.id, 'mb-work-receipts');
  });

  it('rejects a path with a leading, trailing or doubled separator as a miss', () => {
    for (const input of ['/Personal/Receipts', 'Personal/Receipts/', 'Personal//Receipts']) {
      assert.equal(findMailboxExact(DUPLICATE_NAME_TREE, input), undefined, input);
    }
  });

  it('returns undefined for a genuine miss', () => {
    assert.equal(findMailboxExact(DUPLICATE_NAME_TREE, 'Nope/Nowhere'), undefined);
  });

  it('offers the ID, never the bare name, for a candidate that has no path', () => {
    // The name is what the caller just had rejected as ambiguous, so handing it back as a
    // candidate would send them round the same failure forever.
    const tree = [
      { id: 'mb-personal', name: 'Personal' },
      { id: 'mb-personal-receipts', name: 'Receipts', parentId: 'mb-personal' },
      { id: 'mb-loose', name: 'Receipts', parentId: 'mb-gone' },
    ];
    const match = findMailboxExact(tree, 'Receipts');
    assert.ok(match && 'ambiguous' in match);
    assert.deepEqual(match.candidates, ['Personal/Receipts', 'mb-loose']);
    // Every candidate offered has to resolve when pasted back.
    for (const candidate of match.candidates) {
      const again = findMailboxExact(tree, candidate);
      assert.ok(again && 'mailbox' in again, candidate);
    }
  });

  it('does not blame an unrelated broken chain for an ordinary path typo', () => {
    // One orphan elsewhere in the account must not turn every path miss into "paths cannot
    // be computed" — in this very tree, Archive/2026 resolves.
    const tree = [
      { id: 'mb-archive', name: 'Archive', role: 'archive' },
      { id: 'mb-2026', name: '2026', parentId: 'mb-archive' },
      { id: 'mb-orphan', name: 'Orphan', parentId: 'mb-gone' },
    ];
    assert.equal(findMailboxExact(tree, 'Archive/Recepts'), undefined);
    const good = findMailboxExact(tree, 'Archive/2026');
    assert.ok(good && 'mailbox' in good);
    assert.throws(
      () => resolveMailbox(tree, 'Archive/Recepts'),
      (err: Error) => {
        assert.match(err.message, /not found/);
        assert.doesNotMatch(err.message, /cannot be computed|never reaches/);
        return true;
      },
    );
  });

  it('blames the broken chain when the caller actually named the unpathable mailbox', () => {
    const tree = [
      { id: 'mb-archive', name: 'Archive', role: 'archive' },
      { id: 'mb-orphan', name: 'Orphan', parentId: 'mb-gone' },
    ];
    const match = findMailboxExact(tree, 'Archive/Orphan');
    assert.ok(match && 'unwalkable' in match);
    assert.equal(match.id, 'mb-orphan');
  });

  it('round-trips a path through a name carrying stray whitespace', () => {
    const tree = [
      { id: 'mb-work', name: 'Work' },
      { id: 'mb-q1', name: ' Q1', parentId: 'mb-work' },
    ];
    const { paths } = buildMailboxPathMap(tree);
    assert.equal(paths.get('mb-q1'), 'Work/Q1');
    const match = findMailboxExact(tree, paths.get('mb-q1')!);
    assert.ok(match && 'mailbox' in match);
    assert.equal(match.mailbox.id, 'mb-q1');
    // The same normalisation reaches the flat-name branch, so the name a caller would type
    // matches the padded name the server stores.
    const byName = findMailboxExact(tree, 'Q1');
    assert.ok(byName && 'mailbox' in byName);
    assert.equal(byName.mailbox.id, 'mb-q1');
  });

  it('treats a blank or missing name as unpathable rather than emitting an empty segment', () => {
    // A blank root would otherwise yield "/Kid", which the path parser rejects outright —
    // an emitted path that the resolver will not take back.
    const tree = [
      { id: 'mb-root', name: '   ' },
      { id: 'mb-kid', name: 'Kid', parentId: 'mb-root' },
      { id: 'mb-nameless', parentId: null },
    ];
    const { paths, unpathable } = buildMailboxPathMap(tree);
    assert.equal(paths.size, 0);
    assert.deepEqual(unpathable.sort(), ['mb-kid', 'mb-nameless', 'mb-root']);
    for (const emitted of paths.values()) {
      assert.doesNotMatch(emitted, /(^\/)|(\/\/)|(\/$)/);
    }
  });
});
