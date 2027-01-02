import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { tmpdir } from 'os';
import { join } from 'path';
import { JmapClient } from './jmap-client.js';
import { FastmailAuth } from './auth.js';
import { InvalidInputError, PathAccessError } from './coerce.js';
import { mkdtemp, rm, writeFile as fsWriteFile } from 'fs/promises';
import { ACCOUNT_ID } from './testing/jmap-client-request-helpers.js';

// ---------- outgoing attachments: uploadAttachments (read + cap + part shape) ----------

describe('uploadAttachments', () => {
  function clientWithUpload(): JmapClient {
    const auth = new FastmailAuth({ apiToken: 'fake-token' });
    const client = new JmapClient(auth);
    mock.method(client, 'getSession', async () => ({
      apiUrl: 'https://api.example.com/jmap/api/',
      accountId: ACCOUNT_ID,
      capabilities: {},
      uploadUrl: 'https://api.fastmail.com/jmap/upload/{accountId}/',
    }));
    return client;
  }

  it('throws the opt-in error when attachDir is undefined', async () => {
    const client = clientWithUpload();
    await assert.rejects(
      () => client.uploadAttachments([{ path: 'x.pdf' }], undefined, false),
      /FASTMAIL_ATTACH_DIR/,
    );
  });

  it('builds a fresh 4-key part from the server type, defaulting name to the basename', async (t) => {
    const client = clientWithUpload();
    t.mock.method(globalThis, 'fetch', async () => ({
      ok: true, json: async () => ({ accountId: ACCOUNT_ID, blobId: 'blob-up', type: 'application/pdf', size: 5 }),
    }) as any);
    const root = await mkdtemp(join(tmpdir(), 'fastmail-mcp-att-'));
    try {
      await fsWriteFile(join(root, 'report.pdf'), 'hello');
      const parts = await client.uploadAttachments([{ path: 'report.pdf' }], root, false);
      assert.deepEqual(parts, [
        { blobId: 'blob-up', type: 'application/pdf', name: 'report.pdf', disposition: 'attachment' },
      ]);
    } finally {
      await rm(root, { recursive: true, force: true });
    }
  });

  it('builds a 5-key inline part when the composed message displays the cid', async (t) => {
    const client = clientWithUpload();
    t.mock.method(client, 'uploadBlob', async () => ({ blobId: 'blob-img', type: 'image/png', size: 3 }));
    const root = await mkdtemp(join(tmpdir(), 'fastmail-mcp-att-'));
    try {
      await fsWriteFile(join(root, 'logo.png'), 'png');
      const parts = await client.uploadAttachments(
        [{ path: 'logo.png', cid: 'logo' }],
        root,
        false,
        { inlineCids: new Set(['logo']) },
      );
      assert.deepEqual(parts, [
        { blobId: 'blob-img', type: 'image/png', name: 'logo.png', disposition: 'inline', cid: 'logo' },
      ]);
    } finally {
      await rm(root, { recursive: true, force: true });
    }
  });

  // The hard case: the caller gave the file a Content-ID but the message ships no html body
  // that could display it. Fastmail refuses an inline part in that shape outright, so the
  // file rides as an ordinary attachment — keeping its Content-ID, and never dropped.
  it('keeps a cid but disposes it as an attachment when nothing displays it', async (t) => {
    const client = clientWithUpload();
    t.mock.method(client, 'uploadBlob', async () => ({ blobId: 'blob-img', type: 'image/png', size: 3 }));
    const root = await mkdtemp(join(tmpdir(), 'fastmail-mcp-att-'));
    try {
      await fsWriteFile(join(root, 'logo.png'), 'png');
      const parts = await client.uploadAttachments([{ path: 'logo.png', cid: 'logo' }], root, false, {});
      assert.deepEqual(parts, [
        { blobId: 'blob-img', type: 'image/png', name: 'logo.png', disposition: 'attachment', cid: 'logo' },
      ]);
      // And a supplied cid that is simply not among the displayed ones behaves the same.
      const other = await client.uploadAttachments(
        [{ path: 'logo.png', cid: 'logo' }],
        root,
        false,
        { inlineCids: new Set(['something-else']) },
      );
      assert.equal(other[0].disposition, 'attachment');
      assert.equal(other[0].cid, 'logo');
    } finally {
      await rm(root, { recursive: true, force: true });
    }
  });

  it('rejects an invalid caller contentType before any read/upload', async () => {
    const client = clientWithUpload();
    const root = await mkdtemp(join(tmpdir(), 'fastmail-mcp-att-'));
    try {
      await fsWriteFile(join(root, 'f.bin'), 'x');
      await assert.rejects(
        () => client.uploadAttachments([{ path: 'f.bin', contentType: 'not a mime type' }], root, false),
        /invalid contentType/,
      );
    } finally {
      await rm(root, { recursive: true, force: true });
    }
  });

  function fakeHandle(content: Buffer, chunk: number, size = content.length) {
    return {
      handle: {
        read: async (buf: Buffer, off: number, len: number, pos: number) => {
          // FileHandle.read refuses a length that runs past the end of the buffer.
          if (off + len > buf.length) throw new RangeError(`length ${len} at offset ${off} exceeds ${buf.length}`);
          const n = Math.max(0, Math.min(chunk, len, content.length - pos));
          content.copy(buf, off, pos, pos + n);
          return { bytesRead: n, buffer: buf };
        },
        close: async () => {},
      } as any,
      size,
    };
  }

  it('keeps reading a local file until every byte is in, across short reads', async (t) => {
    const client = clientWithUpload();
    const content = Buffer.from('0123456789');
    t.mock.method(JmapClient, 'safeReadPath', async () => fakeHandle(content, 3));
    let uploaded: Buffer | undefined;
    t.mock.method(client, 'uploadBlob', async (data: Buffer, ct: string) => {
      uploaded = Buffer.from(data);
      return { blobId: 'blob-1', type: ct, size: data.length };
    });
    await client.uploadAttachments([{ path: 'f.txt' }], 'unused-root', false);
    assert.deepEqual(uploaded, content);
  });

  it('refuses, naming the file, when the file ends before its stated size', async (t) => {
    const client = clientWithUpload();
    t.mock.method(JmapClient, 'safeReadPath', async () => fakeHandle(Buffer.from('0123'), 3, 10));
    let uploads = 0;
    t.mock.method(client, 'uploadBlob', async () => { uploads++; return { blobId: 'x', type: 'text/plain', size: 1 }; });
    await assert.rejects(
      () => client.uploadAttachments([{ path: 'short.txt' }], 'unused-root', false),
      (err: Error) => {
        assert.match(err.message, /"short\.txt"/);
        assert.match(err.message, /only 4 bytes, fewer than the 10 bytes/);
        return true;
      },
    );
    assert.equal(uploads, 0);
  });

  it('refuses, naming the file, when the file grew past its stated size', async (t) => {
    const client = clientWithUpload();
    t.mock.method(JmapClient, 'safeReadPath', async () => fakeHandle(Buffer.from('0123456789'), 3, 4));
    let uploads = 0;
    t.mock.method(client, 'uploadBlob', async () => { uploads++; return { blobId: 'x', type: 'text/plain', size: 1 }; });
    await assert.rejects(
      () => client.uploadAttachments([{ path: 'grown.txt' }], 'unused-root', false),
      (err: Error) => {
        assert.match(err.message, /"grown\.txt" is now longer than the 4 bytes it had when checked; it changed while being read/);
        return true;
      },
    );
    assert.equal(uploads, 0);
  });

  it('uploads multiple files and returns a part per file (two-pass, in order)', async (t) => {
    const client = clientWithUpload();
    let n = 0;
    t.mock.method(client, 'uploadBlob', async (data: Buffer, ct: string) => ({ blobId: 'blob-' + (++n), type: ct, size: data.length }));
    const root = await mkdtemp(join(tmpdir(), 'fastmail-mcp-att-'));
    try {
      await fsWriteFile(join(root, 'a.txt'), 'aa');
      await fsWriteFile(join(root, 'b.txt'), 'bbb');
      const parts = await client.uploadAttachments([{ path: 'a.txt' }, { path: 'b.txt', contentType: 'text/plain' }], root, false);
      assert.deepEqual(parts.map(p => p.name), ['a.txt', 'b.txt']);
      assert.deepEqual(parts.map(p => p.blobId), ['blob-1', 'blob-2']);
    } finally {
      await rm(root, { recursive: true, force: true });
    }
  });

  it('infers the upload Content-Type from the file extension, falling back to octet-stream', async (t) => {
    const client = clientWithUpload();
    const seen: string[] = [];
    t.mock.method(client, 'uploadBlob', async (data: Buffer, ct: string) => {
      seen.push(ct);
      return { blobId: 'blob-' + seen.length, type: ct, size: data.length };
    });
    // .ics and .eml are the two that change how the mail renders rather than just its
    // icon: a client decides from this header whether to show a calendar invitation or
    // a forwarded message inline. .eml is also what an asAttachment forward writes.
    const names = ['invite.ics', 'original.eml', 'logo.svg', 'notes.md', 'shot.webp', 'old.doc', 'old.xls', 'old.ppt', 'blob.unknownext'];
    const root = await mkdtemp(join(tmpdir(), 'fastmail-mcp-att-'));
    try {
      for (const n of names) await fsWriteFile(join(root, n), 'x');
      await client.uploadAttachments(names.map(path => ({ path })), root, false);
      assert.deepEqual(seen, [
        'text/calendar',
        'message/rfc822',
        'image/svg+xml',
        'text/markdown',
        'image/webp',
        'application/msword',
        'application/vnd.ms-excel',
        'application/vnd.ms-powerpoint',
        'application/octet-stream',
      ]);
    } finally {
      await rm(root, { recursive: true, force: true });
    }
  });

  // ---- the two in-account sources, behind their own opt-in ----

  // The gate is per SOURCE. FASTMAIL_ATTACH_DIR governs reading a local file off disk;
  // these two reference content the account already holds, so the local-disk opt-in has
  // nothing to say about them and refusing them is FASTMAIL_ALLOW_BLOB_ATTACH's job.
  it('refuses a blobId item when blob attaching is off, even with an attach dir set', async () => {
    const client = clientWithUpload();
    await assert.rejects(
      () => client.uploadAttachments([{ blobId: 'G1', name: 'r.pdf' }], '/attach/root', false),
      (e: unknown) => e instanceof InvalidInputError
        && /attachments\[0\] attaches by blobId, which is disabled/.test((e as Error).message)
        && /FASTMAIL_ALLOW_BLOB_ATTACH/.test((e as Error).message),
    );
  });

  it('refuses an emailId + attachmentId item when blob attaching is off', async () => {
    const client = clientWithUpload();
    await assert.rejects(
      () => client.uploadAttachments([{ emailId: 'M1', attachmentId: 'p2', name: 'r.pdf' }], '/attach/root', false),
      (e: unknown) => e instanceof InvalidInputError
        && /attaches by emailId \+ attachmentId, which is disabled/.test((e as Error).message)
        && /FASTMAIL_ALLOW_BLOB_ATTACH/.test((e as Error).message),
    );
  });

  // And the mirror: the blob opt-in does NOT open the local-disk source.
  it('still refuses a path item on the attach-dir gate when only blob attaching is on', async () => {
    const client = clientWithUpload();
    await assert.rejects(
      () => client.uploadAttachments([{ path: 'x.pdf' }], undefined, true),
      (e: unknown) => e instanceof PathAccessError && /FASTMAIL_ATTACH_DIR/.test((e as Error).message),
    );
  });

  it('references a blobId without uploading anything, inferring the type from the name', async (t) => {
    const client = clientWithUpload();
    let uploads = 0;
    t.mock.method(client, 'uploadBlob', async () => { uploads++; return { blobId: 'nope', type: 'x/y', size: 1 }; });
    const parts = await client.uploadAttachments([{ blobId: 'G-stored', name: 'report.pdf' }], undefined, true);
    assert.deepEqual(parts, [
      { blobId: 'G-stored', type: 'application/pdf', name: 'report.pdf', disposition: 'attachment' },
    ]);
    assert.equal(uploads, 0);
  });

  it('lets a caller contentType override the inferred type on a blobId item, through the MIME vet', async () => {
    const client = clientWithUpload();
    const parts = await client.uploadAttachments(
      [{ blobId: 'G-stored', name: 'report.bin', contentType: 'application/pdf' }], undefined, true,
    );
    assert.equal(parts[0].type, 'application/pdf');
    await assert.rejects(
      () => client.uploadAttachments([{ blobId: 'G1', name: 'r.bin', contentType: 'not a mime type' }], undefined, true),
      /invalid contentType/,
    );
  });

  it("resolves an emailId + attachmentId to the part's blob, name and type", async (t) => {
    const client = clientWithUpload();
    t.mock.method(client, 'getAttachmentInfo', async () => ({
      blobId: 'G-part', type: 'image/png', name: 'chart.png', size: 12, matchedBy: 'partId',
    }));
    const parts = await client.uploadAttachments([{ emailId: 'M1', attachmentId: '2' }], undefined, true);
    assert.deepEqual(parts, [
      { blobId: 'G-part', type: 'image/png', name: 'chart.png', disposition: 'attachment' },
    ]);
  });

  it('lets the caller override the resolved name and type of a message part', async (t) => {
    const client = clientWithUpload();
    t.mock.method(client, 'getAttachmentInfo', async () => ({
      blobId: 'G-part', type: 'image/png', name: 'chart.png', size: 12, matchedBy: 'blobId',
    }));
    const parts = await client.uploadAttachments(
      [{ emailId: 'M1', attachmentId: 'G-part', name: 'renamed.png', contentType: 'image/webp', cid: 'chart' }],
      undefined,
      true,
      { inlineCids: new Set(['chart']) },
    );
    assert.deepEqual(parts, [
      { blobId: 'G-part', type: 'image/webp', name: 'renamed.png', disposition: 'inline', cid: 'chart' },
    ]);
  });

  // The compose direction refuses a reference that resolved ONLY by position: an entry
  // number names a different file after any change to the listing, and here the wrong file
  // is baked into a draft that send_draft then transmits.
  it('refuses a message part that resolved only through the entry-number fallback', async (t) => {
    const client = clientWithUpload();
    t.mock.method(client, 'getAttachmentInfo', async () => ({
      blobId: 'G-part', type: 'image/png', name: 'chart.png', matchedBy: 'index',
    }));
    await assert.rejects(
      () => client.uploadAttachments([{ emailId: 'M1', attachmentId: '2' }], undefined, true),
      (e: unknown) => e instanceof InvalidInputError
        && /only as an entry number/.test((e as Error).message)
        && /get_email_attachments/.test((e as Error).message),
    );
  });

  // The rejection is on HOW the reference resolved, never on how the string looks.
  // parseInt("2abc") is 2, so a looks-numeric test would call this the index form — while
  // the resolver rejects it outright as unusable, and a partId of "2" is a real part that
  // such a test would wrongly refuse.
  it('decides the entry-number refusal from the resolution, not from a numeric-looking string', async (t) => {
    const client = clientWithUpload();
    // "2abc" never reaches the index branch at all: the resolver refuses it as unusable.
    t.mock.method(client, 'getAttachmentInfo', async () => {
      throw new InvalidInputError('attachmentId "2abc" is not a usable attachment reference.');
    });
    await assert.rejects(
      () => client.uploadAttachments([{ emailId: 'M1', attachmentId: '2abc' }], undefined, true),
      (e: unknown) => e instanceof InvalidInputError && /not a usable attachment reference/.test((e as Error).message),
    );

    // And a digit string that matched a real partId is accepted, though it looks numeric.
    const digits = clientWithUpload();
    t.mock.method(digits, 'getAttachmentInfo', async () => ({
      blobId: 'G-part', type: 'text/plain', name: 'note.txt', matchedBy: 'partId',
    }));
    const parts = await digits.uploadAttachments([{ emailId: 'M1', attachmentId: '2' }], undefined, true);
    assert.equal(parts[0].blobId, 'G-part');
  });

  // A batch rejects on one bad entry, so the wrap has to say WHICH entry was bad and keep
  // the lookup's own advice about what to pass instead — a caller that gets neither is left
  // re-checking every item by hand.
  it('names the attachments index when a part does not resolve, keeping the advice', async (t) => {
    const client = clientWithUpload();
    t.mock.method(client, 'getAttachmentInfo', async () => {
      throw new InvalidInputError(
        'Attachment not found: attachmentId "p404" matches no part of that message. ' +
        'List its parts with get_email_attachments and pass a partId or blobId from it.'
      );
    });
    await assert.rejects(
      () => client.uploadAttachments([{ emailId: 'M1', attachmentId: 'p404' }], undefined, true),
      (e: unknown) => e instanceof InvalidInputError
        && /attachments\[0\]/.test((e as Error).message)
        && /matches no part of that message/.test((e as Error).message)
        && /get_email_attachments/.test((e as Error).message),
    );
  });

  // The wrap is by CLASS. A transport failure is not a caller mistake and must not be
  // relabelled as one — that would send the caller off correcting ids that were fine.
  it('does not relabel a transport failure as bad caller input', async (t) => {
    const client = clientWithUpload();
    t.mock.method(client, 'getAttachmentInfo', async () => {
      throw new Error('socket hang up');
    });
    await assert.rejects(
      () => client.uploadAttachments([{ emailId: 'M1', attachmentId: 'p2' }], undefined, true),
      (e: unknown) => !(e instanceof InvalidInputError) && /socket hang up/.test((e as Error).message),
    );
  });

  // coerceAttachments guarantees exactly one source, but that guarantee lives in another
  // module. If a future source were added there and not here, this dispatch would fall
  // through to the path branch with no path — an attachment built from a file nobody named.
  it('refuses a spec that reaches it naming no source at all', async () => {
    const client = clientWithUpload();
    await assert.rejects(
      () => client.uploadAttachments([{ name: 'orphan.pdf' } as any], '/attach/root', true),
      (e: unknown) => e instanceof InvalidInputError && /names no source/.test((e as Error).message),
    );
  });

  it('keeps parts in spec order across a mixed batch of sources', async (t) => {
    const client = clientWithUpload();
    t.mock.method(client, 'uploadBlob', async () => ({ blobId: 'blob-local', type: 'text/plain', size: 2 }));
    t.mock.method(client, 'getAttachmentInfo', async () => ({
      blobId: 'G-part', type: 'image/png', name: 'chart.png', matchedBy: 'partId',
    }));
    const root = await mkdtemp(join(tmpdir(), 'fastmail-mcp-att-'));
    try {
      await fsWriteFile(join(root, 'a.txt'), 'aa');
      const parts = await client.uploadAttachments(
        [{ blobId: 'G-stored', name: 'first.pdf' }, { path: 'a.txt' }, { emailId: 'M1', attachmentId: 'p9' }],
        root,
        true,
      );
      assert.deepEqual(parts.map((p) => p.blobId), ['G-stored', 'blob-local', 'G-part']);
      assert.deepEqual(parts.map((p) => p.name), ['first.pdf', 'a.txt', 'chart.png']);
    } finally {
      await rm(root, { recursive: true, force: true });
    }
  });

  it('validates every file before uploading any — a later bad path uploads zero blobs (no orphans)', async (t) => {
    const client = clientWithUpload();
    let uploads = 0;
    t.mock.method(client, 'uploadBlob', async () => { uploads++; return { blobId: 'x', type: 'text/plain', size: 1 }; });
    const root = await mkdtemp(join(tmpdir(), 'fastmail-mcp-att-'));
    try {
      await fsWriteFile(join(root, 'good.txt'), 'ok');
      await assert.rejects(
        // good.txt validates+opens in pass 1, then the escaping path rejects — pass 2 never runs.
        () => client.uploadAttachments([{ path: 'good.txt' }, { path: '../escape.txt' }], root, false),
        /must be within/,
      );
      assert.equal(uploads, 0);
    } finally {
      await rm(root, { recursive: true, force: true });
    }
  });
});
