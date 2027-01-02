import { describe, it, beforeEach } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient } from './jmap-client.js';
import { InvalidInputError } from './coerce.js';
import { callArguments } from './testing/mock-calls.js';
import { ACCOUNT_ID, stubRequests } from './testing/jmap-client-request-helpers.js';
import { makeClient } from './testing/jmap-client-mailbox-helpers.js';

// ---------- deleteMailbox ----------

describe('deleteMailbox', () => {
  let client: JmapClient;

  const PROJECTS = { id: 'mb-projects', name: 'Projects', role: null, parentId: null, myRights: { mayDelete: true }, totalEmails: 0 };
  const OLD = { id: 'mb-old', name: 'Old', role: null, parentId: 'mb-projects', myRights: { mayDelete: true }, totalEmails: 0, sortOrder: 5 };
  const ROLE_ARCHIVE = { id: 'mb-archive', name: 'Archive', role: 'archive', parentId: null, myRights: { mayDelete: true }, totalEmails: 0 };
  // The in-batch copy differs from the first read, so the echo's source can be told apart.
  const OLD_AS_DESTROYED = { ...OLD, sortOrder: 9 };

  beforeEach(() => {
    client = makeClient();
  });

  type Opts = { list?: any[]; state?: any; set?: (ids: string[]) => any; echo?: any[] | null; destroyResponse?: any };

  // The read answers with `list` and `state` (null omits it); a destroy succeeds unless `set`
  // says otherwise, so a removed check shows up as "a Mailbox/set was sent", not a stub crash.
  function stubDelete(opts: Opts = {}) {
    const list = opts.list ?? [PROJECTS, OLD, ROLE_ARCHIVE];
    return stubRequests(client, async (req) => {
      if (!req.methodCalls.some(c => c[0] === 'Mailbox/set')) {
        const read: any = { list };
        if (opts.state !== null) read.state = opts.state ?? 'state-1';
        return { methodResponses: [['Mailbox/get', read, 'mailboxes']] };
      }
      if (opts.destroyResponse !== undefined) return opts.destroyResponse;
      const ids: string[] = (req.methodCalls[1][1] as any).destroy;
      const echo = opts.echo === null ? undefined : (opts.echo ?? [OLD_AS_DESTROYED]);
      return {
        methodResponses: [
          echo === undefined ? ['error', { type: 'serverFail' }, 'doomedMailbox'] : ['Mailbox/get', { list: echo }, 'doomedMailbox'],
          opts.set ? opts.set(ids) : ['Mailbox/set', { destroyed: ids }, 'deleteMailbox'],
        ],
      };
    });
  }

  function setWasSent(makeReq: ReturnType<typeof stubRequests>): boolean {
    return makeReq.mock.calls.some(c => c.arguments[0].methodCalls.some(m => m[0] === 'Mailbox/set'));
  }

  it('destroys with the read state as ifInState and onDestroyRemoveEmails false, echoing the in-batch copy', async () => {
    const makeReq = stubDelete();
    const result = await client.deleteMailbox('Projects/Old');
    assert.equal(makeReq.mock.callCount(), 2);
    const request = callArguments(makeReq, 1)[0];
    assert.deepEqual(request.using, ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail']);
    const batch = request.methodCalls;
    assert.equal(batch.length, 2);
    assert.deepEqual(batch[0], ['Mailbox/get', { accountId: ACCOUNT_ID, ids: ['mb-old'] }, 'doomedMailbox']);
    assert.equal(batch[1][0], 'Mailbox/set');
    assert.equal(batch[1][2], 'deleteMailbox');
    const set: any = batch[1][1];
    assert.deepEqual(set.destroy, ['mb-old']);
    assert.equal(set.ifInState, 'state-1');
    assert.strictEqual(set.onDestroyRemoveEmails, false);
    assert.deepEqual(result, { deleted: 'mb-old', deletedMailbox: OLD_AS_DESTROYED });
  });

  it('succeeds without deletedMailbox when the in-batch read fails after a confirmed destroy', async () => {
    stubDelete({ echo: null });
    assert.deepEqual(await client.deleteMailbox('mb-old'), { deleted: 'mb-old' });
  });

  it('succeeds without deletedMailbox when the in-batch read comes back empty', async () => {
    stubDelete({ echo: [] });
    assert.deepEqual(await client.deleteMailbox('mb-old'), { deleted: 'mb-old' });
  });

  async function assertRefused(list: any[], ref: string, cls: 'input' | 'plain', pattern: RegExp, state?: any) {
    client = makeClient();
    const makeReq = stubDelete({ list, state });
    await assert.rejects(
      () => client.deleteMailbox(ref),
      (err: Error) => {
        if (cls === 'input') assert.ok(err instanceof InvalidInputError, err.message);
        else assert.equal(err.name, 'Error', err.message);
        assert.match(err.message, pattern);
        assert.doesNotMatch(err.message, /web interface|Fastmail client/i);
        return true;
      },
    );
    assert.equal(setWasSent(makeReq), false, 'no Mailbox/set may be sent');
  }

  it('refuses a role mailbox even when mayDelete is true', async () => {
    await assertRefused([ROLE_ARCHIVE], 'mb-archive', 'input', /role "archive".*so this tool will not destroy one it could never put back\.$/);
  });

  it('names the mailbox by its path and id in a refusal, or by its name when it has no path', async () => {
    await assertRefused(
      [PROJECTS, { ...OLD, totalEmails: 3 }], 'mb-old', 'input',
      /^Cannot delete mailbox "Projects\/Old" \(id "mb-old"\): /,
    );
    await assertRefused(
      [{ ...OLD, parentId: 'mb-gone', totalEmails: 3 }], 'mb-old', 'input',
      /^Cannot delete mailbox "Old" \(id "mb-old"\): /,
    );
  });

  it('gives the role refusal when the mailbox fails both the role and the rights check', async () => {
    await assertRefused([{ ...ROLE_ARCHIVE, myRights: { mayDelete: false } }], 'mb-archive', 'input', /role "archive"/);
  });

  it('refuses a mailbox whose role is absent, failing closed', async () => {
    const { role: _role, ...noRole } = OLD;
    await assertRefused([PROJECTS, noRole], 'mb-old', 'input', /reported no role/);
  });

  it('refuses unless myRights.mayDelete is exactly true', async () => {
    const { myRights: _rights, ...noRights } = OLD;
    for (const mb of [
      { ...OLD, myRights: { mayDelete: false } },
      { ...OLD, myRights: { mayDelete: 'true' } },
      { ...OLD, myRights: { mayDelete: 1 } },
      noRights,
    ]) {
      await assertRefused(
        [PROJECTS, mb], 'mb-old', 'plain',
        /^Cannot delete mailbox "Projects\/Old" \(id "mb-old"\): the server does not grant .*mayDelete is not true/,
      );
    }
  });

  it('refuses a mailbox that holds mail, with the count and the tools to move it', async () => {
    await assertRefused([PROJECTS, { ...OLD, totalEmails: 3 }], 'mb-old', 'input', /holds 3 messages\..*move_email.*remove_labels/);
  });

  it('names no delete tool in the mail refusal', async () => {
    client = makeClient();
    stubDelete({ list: [PROJECTS, { ...OLD, totalEmails: 3 }] });
    await assert.rejects(() => client.deleteMailbox('mb-old'), (err: Error) => {
      assert.doesNotMatch(err.message, /delete_email|bulk_delete/);
      return true;
    });
  });

  it('refuses a mailbox whose totalEmails is absent, failing closed', async () => {
    const { totalEmails: _total, ...noCount } = OLD;
    await assertRefused([PROJECTS, noCount], 'mb-old', 'input', /did not report a valid message count.*never deletes mail\.$/);
  });

  it('refuses a totalEmails that is negative or not a whole number, failing closed', async () => {
    for (const totalEmails of [-1, 1.5]) {
      await assertRefused([PROJECTS, { ...OLD, totalEmails }], 'mb-old', 'input', /did not report a valid message count/);
    }
  });

  it('refuses a reference matching no mailbox after the read alone', async () => {
    client = makeClient();
    const makeReq = stubDelete();
    await assert.rejects(() => client.deleteMailbox('Nowhere'), InvalidInputError);
    assert.equal(makeReq.mock.callCount(), 1);
    assert.equal(setWasSent(makeReq), false);
  });

  it('refuses a mailbox with a child and points at list_mailboxes, never at deleting the child', async () => {
    const child = { ...OLD, id: 'mb-child', name: 'Child', parentId: 'mb-old' };
    await assertRefused([PROJECTS, OLD, child], 'mb-old', 'input', /has 1 child mailbox\..*list_mailboxes with parent: "mb-old"/);
    client = makeClient();
    stubDelete({ list: [PROJECTS, OLD, child] });
    await assert.rejects(() => client.deleteMailbox('mb-old'), (err: Error) => {
      assert.doesNotMatch(err.message, /delete the child|delete each/i);
      return true;
    });
  });

  it('names mail and children together in one refusal', async () => {
    const child = { ...OLD, id: 'mb-child', name: 'Child', parentId: 'mb-old' };
    const child2 = { ...child, id: 'mb-child2', name: 'Child2' };
    await assertRefused(
      [PROJECTS, { ...OLD, totalEmails: 1 }, child, child2], 'mb-old', 'input',
      new RegExp(
        '^Cannot delete mailbox "Projects/Old" \\(id "mb-old"\\): it holds 1 message, and it has 2 child mailboxes\\. ' +
          'This tool deletes one empty mailbox with no children at a time, and never deletes mail\\. ' +
          'Move the mail out with move_email or bulk_move, or take the label off with remove_labels or bulk_remove_labels\\. ' +
          'list_mailboxes with parent: "mb-old" lists them\\.$',
      ),
    );
  });

  it('refuses before writing when the read carries no state, or a non-string one', async () => {
    for (const state of [null, 7]) {
      await assertRefused([PROJECTS, OLD], 'mb-old', 'plain', /no Mailbox state.*nothing was deleted/, state);
    }
  });

  it('refuses a blank mailbox before any request', async () => {
    for (const blank of ['', '   ']) {
      client = makeClient();
      const makeReq = stubDelete();
      await assert.rejects(
        () => client.deleteMailbox(blank),
        (err: Error) => err instanceof InvalidInputError &&
          err.message === 'mailbox cannot be empty; pass the id, role, name or path of the mailbox to delete',
      );
      assert.equal(makeReq.mock.callCount(), 0);
    }
  });

  it('refuses an ambiguous flat name without writing', async () => {
    const dupe = { ...OLD, id: 'mb-old2', parentId: null };
    await assertRefused([PROJECTS, OLD, dupe], 'Old', 'input', /ambiguous/);
  });

  // #252: id-first resolution would send a name that is also another mailbox's id to that other one.
  it('refuses a reference that is one mailbox\'s id and another\'s name, naming both', async () => {
    const idWork = { ...OLD, id: 'Work', name: 'Old', parentId: null };
    const namedWork = { ...OLD, id: 'M2', name: 'Work', parentId: null, totalEmails: 5 };
    await assertRefused(
      [idWork, namedWork], 'Work', 'input',
      new RegExp(
        '^Mailbox "Work" is ambiguous: it is the id of one mailbox and the role, name or path of another, so it cannot ' +
          'say which to delete\\. Nothing was deleted\\. Retry with the other mailbox\'s id, or with the path of the one ' +
          'whose id it is\\. Candidates: mailbox "Old" \\(id "Work"\\); mailbox "Work" \\(id "M2"\\)$',
      ),
    );
  });

  it('offers no path retry when the id-holder\'s own path is the refused reference', async () => {
    const idWork = { ...OLD, id: 'Work', name: 'work', parentId: null };
    const namedWork = { ...OLD, id: 'M2', name: 'Work', parentId: 'mb-projects' };
    await assertRefused(
      [PROJECTS, idWork, namedWork], 'Work', 'input',
      /Nothing was deleted\. Retry with the other mailbox's id\. Candidates: mailbox "work" \(id "Work"\); mailbox "Projects\/Work" \(id "M2"\)$/,
    );
    const nested = { ...OLD, id: 'Projects/Old' };
    const stray = { ...OLD, id: 'mb-stray', name: 'Projects/Old', parentId: null };
    await assertRefused([PROJECTS, nested, stray], 'Projects/Old', 'input', /Retry with the other mailbox's id\. Candidates: /);
    const orphanWork = { ...OLD, id: 'Work', name: 'Old', parentId: 'mb-gone' };
    await assertRefused([orphanWork, namedWork, PROJECTS], 'Work', 'input', /Retry with the other mailbox's id\. Candidates: mailbox "Old" \(id "Work"\)/);
  });

  it('refuses an id that is also another mailbox\'s role only', async () => {
    const idJunk = { ...OLD, id: 'junk', name: 'Old', parentId: null };
    const spam = { ...ROLE_ARCHIVE, id: 'mb-spam', name: 'Spam', role: 'junk' };
    await assertRefused([idJunk, spam], 'junk', 'input', /id "junk"\); mailbox "Spam" \(id "mb-spam"\)$/);
  });

  it('refuses an id that is also a nested mailbox\'s flat name only, padded and beside an unpathable mailbox', async () => {
    const idOld = { ...OLD, id: 'Old', name: 'Stray', parentId: null };
    const orphan = { ...OLD, id: 'mb-orphan', name: 'Orphan', parentId: 'mb-gone' };
    await assertRefused(
      [PROJECTS, OLD, idOld, orphan], ' Old ', 'input',
      /mailbox "Stray" \(id "Old"\); mailbox "Projects\/Old" \(id "mb-old"\)$/,
    );
  });

  it('leaves a role reference to the role refusal when a folder is also named after the role', async () => {
    const named = { ...OLD, id: 'mb-custom', name: 'archive', parentId: null };
    await assertRefused([ROLE_ARCHIVE, named], 'archive', 'input', /^Cannot delete mailbox "Archive" \(id "mb-archive"\): .*role "archive"/);
  });

  it('refuses an id that is also another mailbox\'s path only', async () => {
    const idPath = { ...OLD, id: 'Projects/Old', name: 'Stray', parentId: null };
    await assertRefused([PROJECTS, OLD, idPath], 'Projects/Old', 'input', /mailbox "Stray" \(id "Projects\/Old"\); mailbox "Projects\/Old" \(id "mb-old"\)$/);
  });

  it('still deletes by an id that no other mailbox answers to, even one that is also its own name', async () => {
    const self = { ...OLD, id: 'Old', parentId: null };
    stubDelete({ list: [self, { ...OLD, id: 'mb-other', name: 'Older', parentId: null }], echo: [self] });
    assert.deepEqual(await client.deleteMailbox(' Old '), { deleted: 'Old', deletedMailbox: self });
  });

  it('keeps a hostile mailbox name on one line, with its double quote swapped', async () => {
    client = makeClient();
    stubDelete({ list: [{ ...OLD, parentId: null, name: 'Evil\n"Injected', totalEmails: 2 }] });
    await assert.rejects(() => client.deleteMailbox('mb-old'), (err: Error) => {
      assert.ok(!err.message.includes('\n'), err.message);
      assert.ok(!err.message.includes('"Injected'), err.message);
      return true;
    });
  });

  for (const type of ['mailboxHasEmail', 'mailboxHasChild', 'notFound']) {
    it(`reports a server ${type} as caller-fixable input`, async () => {
      stubDelete({ set: ids => ['Mailbox/set', { notDestroyed: { [ids[0]]: { type } } }, 'deleteMailbox'] });
      await assert.rejects(() => client.deleteMailbox('mb-old'), (err: Error) => {
        assert.ok(err instanceof InvalidInputError, err.message);
        assert.equal(err.message, `Failed to delete mailbox: ${type}`);
        return true;
      });
    });
  }

  it('reports a server forbidden as a plain Error', async () => {
    stubDelete({ set: ids => ['Mailbox/set', { notDestroyed: { [ids[0]]: { type: 'forbidden' } } }, 'deleteMailbox'] });
    await assert.rejects(() => client.deleteMailbox('mb-old'), (err: Error) => {
      assert.ok(!(err instanceof InvalidInputError));
      assert.equal(err.message, 'Failed to delete mailbox: forbidden');
      return true;
    });
  });

  it('reports a method-level stateMismatch as nothing deleted, retryable', async () => {
    stubDelete({ set: () => ['error', { type: 'stateMismatch' }, 'deleteMailbox'] });
    await assert.rejects(() => client.deleteMailbox('mb-old'), (err: Error) => {
      assert.ok(!(err instanceof InvalidInputError));
      assert.equal(
        err.message,
        'The mailboxes changed since they were read, so mailbox "Projects/Old" (id "mb-old") was not deleted; nothing was deleted. ' +
          'Retry the delete_mailbox call: it re-reads them first. The change may be unrelated to this mailbox, such as new ' +
          'mail arriving.',
      );
      return true;
    });
  });

  it('reports any other method-level error on the destroy as that error, not as a state change', async () => {
    stubDelete({ set: () => ['error', { type: 'serverFail' }, 'deleteMailbox'] });
    await assert.rejects(() => client.deleteMailbox('mb-old'), /^Error: JMAP error: serverFail$/);
  });

  it('reports a destroy response that is missing or malformed as such', async () => {
    for (const [destroyResponse, pattern] of [
      [{}, /missing expected method at index 1/],
      [{ methodResponses: [['Mailbox/get', { list: [] }, 'doomedMailbox'], ['error']] }, /malformed/],
    ] as const) {
      client = makeClient();
      stubDelete({ destroyResponse });
      await assert.rejects(() => client.deleteMailbox('mb-old'), pattern);
    }
  });

  it('fails when the server neither confirms nor refuses the destroy', async () => {
    stubDelete({ set: () => ['Mailbox/set', { destroyed: [] }, 'deleteMailbox'] });
    await assert.rejects(() => client.deleteMailbox('mb-old'), (err: Error) => {
      assert.ok(!(err instanceof InvalidInputError));
      assert.match(err.message, /neither confirmed nor refused.*list_mailboxes/);
      return true;
    });
  });

  it('reports a malformed notDestroyed entry as a refusal with a fallback reason', async () => {
    for (const entry of [null, 'oops']) {
      client = makeClient();
      stubDelete({ set: ids => ['Mailbox/set', { notDestroyed: { [ids[0]]: entry } }, 'deleteMailbox'] });
      await assert.rejects(() => client.deleteMailbox('mb-old'), (err: Error) => {
        assert.ok(!(err instanceof InvalidInputError), JSON.stringify(entry));
        assert.equal(err.message, 'Failed to delete mailbox: unknown - the server gave no error details', JSON.stringify(entry));
        return true;
      });
    }
  });

  it('reports an id both destroyed and not destroyed as a contradictory answer', async () => {
    stubDelete({ set: ids => ['Mailbox/set', { destroyed: ids, notDestroyed: { [ids[0]]: { type: 'forbidden' } } }, 'deleteMailbox'] });
    await assert.rejects(() => client.deleteMailbox('mb-old'), (err: Error) => {
      assert.ok(!(err instanceof InvalidInputError));
      assert.match(err.message, /contradictory: it both confirmed and refused it\. Call list_mailboxes/);
      return true;
    });
  });

  it('treats an echo for a different id as no echo', async () => {
    stubDelete({ echo: [{ ...OLD_AS_DESTROYED, id: 'mb-other' }] });
    assert.deepEqual(await client.deleteMailbox('mb-old'), { deleted: 'mb-old' });
  });

  it('picks the echo by id when the in-batch read returns several', async () => {
    stubDelete({ echo: [{ ...OLD_AS_DESTROYED, id: 'mb-other' }, OLD_AS_DESTROYED] });
    assert.deepEqual(await client.deleteMailbox('mb-old'), { deleted: 'mb-old', deletedMailbox: OLD_AS_DESTROYED });
  });

  it('warns when the echo shows the destroyed mailbox held mail', async () => {
    const echoed = { ...OLD_AS_DESTROYED, totalEmails: 4 };
    stubDelete({ echo: [echoed] });
    assert.deepEqual(await client.deleteMailbox('mb-old'), {
      deleted: 'mb-old',
      deletedMailbox: echoed,
      warning:
        'Warning: the server destroyed mailbox "Projects/Old" (id "mb-old"), which at the moment of the destroy held 4 messages. ' +
        'Its mail may have been removed with it; check Trash.',
    });
  });

  it('warns when the echo shows the destroyed mailbox had a role', async () => {
    stubDelete({ echo: [{ ...OLD_AS_DESTROYED, role: 'archive', totalEmails: 2 }] });
    const result = await client.deleteMailbox('mb-old');
    assert.match(result.warning ?? '', /held 2 messages and had the role "archive"\. Its mail may have been removed/);
    client = makeClient();
    stubDelete({ echo: [{ ...OLD_AS_DESTROYED, role: 'archive' }] });
    assert.match((await client.deleteMailbox('mb-old')).warning ?? '', /moment of the destroy had the role "archive"\./);
  });

  it('says "1 message" in the singular and "2 messages" in the plural', async () => {
    for (const [totalEmails, phrase] of [[1, 'held 1 message.'], [2, 'held 2 messages.']] as const) {
      client = makeClient();
      stubDelete({ echo: [{ ...OLD_AS_DESTROYED, totalEmails }] });
      const warning = (await client.deleteMailbox('mb-old')).warning ?? '';
      assert.ok(warning.includes(`moment of the destroy ${phrase} Its mail may have been removed`), warning);
    }
  });

  it('reports a malformed echoed count as unknown, never as a number of messages', async () => {
    for (const totalEmails of ['0', null, -1, 1.5]) {
      client = makeClient();
      stubDelete({ echo: [{ ...OLD_AS_DESTROYED, totalEmails }] });
      assert.equal(
        (await client.deleteMailbox('mb-old')).warning,
        'Warning: the server destroyed mailbox "Projects/Old" (id "mb-old"). The server did not report a valid message ' +
          'count for it at the moment of the destroy, so it cannot be shown to have been empty. ' +
          'Check Trash.',
        JSON.stringify(totalEmails),
      );
    }
  });

  it('reports a malformed echoed role as unknown, never quoting it as a role', async () => {
    for (const role of [7, { name: 'archive' }]) {
      client = makeClient();
      stubDelete({ echo: [{ ...OLD_AS_DESTROYED, role }] });
      assert.equal(
        (await client.deleteMailbox('mb-old')).warning,
        'Warning: the server destroyed mailbox "Projects/Old" (id "mb-old"). The server reported its role in a form ' +
          'that is not a role name, so it cannot be shown to have been an ordinary folder. ' +
          'Check Trash.',
        JSON.stringify(role),
      );
    }
  });

  it('gives no warning when the echo shows a count of 0 and a null role', async () => {
    stubDelete({ echo: [OLD_AS_DESTROYED] });
    assert.equal((await client.deleteMailbox('mb-old')).warning, undefined);
  });

  it('gives no warning when the echo omits totalEmails and role', async () => {
    const { totalEmails: _t, role: _r, ...bare } = OLD_AS_DESTROYED;
    stubDelete({ echo: [bare] });
    assert.deepEqual(await client.deleteMailbox('mb-old'), { deleted: 'mb-old', deletedMailbox: bare });
  });
});
