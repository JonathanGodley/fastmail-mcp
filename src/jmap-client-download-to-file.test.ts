import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { tmpdir } from 'os';
import { join } from 'path';
import { FastmailAuth } from './auth.js';
import { mkdtemp, rm, writeFile as fsWriteFile, readFile } from 'fs/promises';
import { formatSavedAttachment } from './response-formatters.js';
import { makeClient } from './testing/jmap-client-mailbox-helpers.js';

// ---------- downloadAttachmentToFile: exclusive-create discipline ----------

// downloadAttachmentToFile writes with O_EXCL ('wx') so a symlink planted at the target
// during the download is never followed. Overwriting a plain file therefore takes the
// EEXIST -> re-validate -> unlink -> rewrite path, and the REWRITE has to keep 'wx':
// the unlink frees the name, so a default-flag rewrite would re-open exactly the symlink
// window the exclusive first write closed. Only the flag actually passed to the second
// write proves that, and it is invisible from the filesystem afterwards — so this loads a
// private second copy of the client and the jmap-*.ts modules it imports, with 'fs/promises'
// redirected to a recording wrapper, and reads the flags off the recorded calls. The redirect
// is keyed on the importing module's URL, so nothing else in the process sees it.
const FS_RECORDER = 'data:text/javascript,' + encodeURIComponent(`
export * from 'node:fs/promises';
import { writeFile as realWriteFile } from 'node:fs/promises';
export const writeFileCalls = [];
export function writeFile(path, data, options) {
  writeFileCalls.push({ path, options });
  return realWriteFile(path, data, options);
}
`);

describe('downloadAttachmentToFile write flags', () => {
  it('uses an exclusive create on BOTH writes when replacing an existing file', async (t) => {
    // Module hooks that can redirect a builtin arrived in Node 22.15; below that the
    // flags are not observable and the case is reported as skipped rather than passing
    // on nothing.
    const nodeModule = await import('node:module') as any;
    if (typeof nodeModule.registerHooks !== 'function') {
      t.skip('module hooks (registerHooks) are not available on this Node version');
      return;
    }

    const freshUrl = new URL('./jmap-client.ts?fs-recorder=1', import.meta.url).href;
    const hooks = nodeModule.registerHooks({
      resolve(specifier: string, context: any, nextResolve: any) {
        if (
          (specifier === 'fs/promises' || specifier === 'node:fs/promises') &&
          String(context.parentURL).includes('fs-recorder=1')
        ) {
          return { url: FS_RECORDER, shortCircuit: true };
        }
        const resolved = nextResolve(specifier, context);
        // The write itself is in a module the client imports, so the mark is carried to those.
        if (specifier.startsWith('./jmap-') && String(context.parentURL).includes('fs-recorder=1')) {
          return { ...resolved, url: `${resolved.url}?fs-recorder=1` };
        }
        return resolved;
      },
    });

    const root = await mkdtemp(join(tmpdir(), 'fastmail-mcp-toctou-'));
    try {
      const fresh = await import(freshUrl) as any;
      const recorder = await import(FS_RECORDER) as any;
      recorder.writeFileCalls.length = 0;

      const client = new fresh.JmapClient(new FastmailAuth({ apiToken: 'fake-token' }));
      // The network half is not what is under test; the bytes just have to arrive.
      mock.method(client, 'fetchAttachmentBuffer', async () => ({
        buffer: Buffer.from('NEW BYTES'),
        url: 'https://www.fastmailusercontent.com/jmap/download/acct/blob/report.txt',
        name: 'report.txt',
        type: 'text/plain',
        blobId: 'blob-1',
      }));
      const guard = mock.method(fresh.JmapClient, 'safeWritePath');

      // A pre-existing plain file at the target is what forces the EEXIST branch.
      await fsWriteFile(join(root, 'report.txt'), 'OLD BYTES');
      const result = await client.downloadAttachmentToFile('e1', 'a1', 'report.txt', root);

      // Overwriting a plain file still works end to end.
      assert.equal(await readFile(result.savedPath, 'utf8'), 'NEW BYTES');

      const calls = recorder.writeFileCalls;
      assert.equal(calls.length, 2, 'expected the exclusive write plus the post-unlink rewrite');
      assert.deepEqual(calls[0].options, { flag: 'wx' }, 'first write must be an exclusive create');
      assert.deepEqual(calls[1].options, { flag: 'wx' }, 'rewrite after the unlink must ALSO be an exclusive create');

      // Three guard calls: before the fetch, immediately before the write, and again
      // after EEXIST — the last one is what refuses a symlink planted at the target.
      assert.equal(guard.mock.calls.length, 3);
    } finally {
      hooks.deregister();
      await rm(root, { recursive: true, force: true });
    }
  });
});

describe('downloadAttachmentToFile replaced flag', () => {
  async function saveInto(root: string) {
    const client = makeClient();
    mock.method(client, 'fetchAttachmentBuffer', async () => ({
      buffer: Buffer.from('NEW BYTES'),
      url: 'https://www.fastmailusercontent.com/jmap/download/acct/blob/report.txt',
      name: 'report.txt',
      type: 'text/plain',
      blobId: 'blob-1',
    }));
    return client.downloadAttachmentToFile('e1', 'a1', 'report.txt', root);
  }

  it('reports that an existing file at the path was replaced', async () => {
    const root = await mkdtemp(join(tmpdir(), 'fastmail-mcp-replace-'));
    try {
      await fsWriteFile(join(root, 'report.txt'), 'OLD BYTES');
      const result = await saveInto(root);
      assert.equal(result.replaced, true);
      assert.match(formatSavedAttachment(result), /replaced an existing file/);
    } finally {
      await rm(root, { recursive: true, force: true });
    }
  });

  it('reports no replacement for a new file', async () => {
    const root = await mkdtemp(join(tmpdir(), 'fastmail-mcp-replace-'));
    try {
      const result = await saveInto(root);
      assert.equal(result.replaced, false);
      assert.doesNotMatch(formatSavedAttachment(result), /replaced/);
      assert.match(formatSavedAttachment(result), / bytes\)$/);
    } finally {
      await rm(root, { recursive: true, force: true });
    }
  });
});
