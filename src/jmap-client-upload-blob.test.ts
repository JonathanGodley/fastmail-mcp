import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient } from './jmap-client.js';
import { FastmailAuth } from './auth.js';
import { callArguments } from './testing/mock-calls.js';
import { ACCOUNT_ID } from './testing/jmap-client-request-helpers.js';

// ---------- outgoing attachments: uploadBlob ----------

describe('uploadBlob', () => {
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

  it('POSTs raw bytes to the {accountId}-substituted uploadUrl with an explicit (non-json) Content-Type', async (t) => {
    const client = clientWithUpload();
    let captured: any;
    t.mock.method(globalThis, 'fetch', async (url: any, init: any) => {
      captured = { url, init };
      return { ok: true, json: async () => ({ accountId: ACCOUNT_ID, blobId: 'blob-9', type: 'application/pdf', size: 3 }) } as any;
    });

    const result = await client.uploadBlob(Buffer.from([1, 2, 3]), 'application/pdf');

    assert.equal(captured.url, `https://api.fastmail.com/jmap/upload/${ACCOUNT_ID}/`);
    assert.equal(captured.init.method, 'POST');
    assert.equal(captured.init.headers['Content-Type'], 'application/pdf');
    assert.notEqual(captured.init.headers['Content-Type'], 'application/json');
    assert.equal(captured.init.headers['Authorization'], 'Bearer fake-token');
    // Body is the raw bytes (a BufferSource view), never a JSON string.
    assert.equal(typeof captured.init.body === 'string', false);
    assert.equal(captured.init.body.byteLength, 3);
    assert.equal(result.blobId, 'blob-9');
    assert.equal(result.type, 'application/pdf');
  });

  it('uses the server-returned type as authoritative even if it differs from what we sent', async (t) => {
    const client = clientWithUpload();
    t.mock.method(globalThis, 'fetch', async () => ({
      ok: true, json: async () => ({ accountId: ACCOUNT_ID, blobId: 'b', type: 'image/png', size: 1 }),
    }) as any);
    const result = await client.uploadBlob(Buffer.from([0]), 'application/octet-stream');
    assert.equal(result.type, 'image/png');
  });

  it('throws when the session has no uploadUrl', async () => {
    const auth = new FastmailAuth({ apiToken: 'fake-token' });
    const client = new JmapClient(auth);
    mock.method(client, 'getSession', async () => ({ apiUrl: 'x', accountId: ACCOUNT_ID, capabilities: {} }));
    await assert.rejects(() => client.uploadBlob(Buffer.from([1]), 'text/plain'), /Upload capability not available/);
  });

  it('throws when the server response carries no blobId', async (t) => {
    const client = clientWithUpload();
    t.mock.method(globalThis, 'fetch', async () => ({ ok: true, json: async () => ({}) }) as any);
    await assert.rejects(() => client.uploadBlob(Buffer.from([1]), 'text/plain'), /no blobId/);
  });
});

// ---------- attachment upload: token-bearing request discipline ----------

describe('uploadBlob request discipline', () => {
  // The upload host and the advertised ceiling both come from the session, so the stub
  // carries a Fastmail-shaped uploadUrl (the post-substitution allowlist check rejects
  // anything else) and a small maxSizeUpload.
  const SESSION_WITH_UPLOAD = {
    apiUrl: 'https://api.example.com/jmap/api/',
    accountId: ACCOUNT_ID,
    capabilities: { 'urn:ietf:params:jmap:core': { maxSizeUpload: 1024 } },
    uploadUrl: 'https://api.fastmail.com/jmap/upload/{accountId}/',
    downloadUrl: 'https://www.fastmailusercontent.com/jmap/download/{accountId}/{blobId}/{name}?type={type}',
  };

  function makeUploadClient(): JmapClient {
    const auth = new FastmailAuth({ apiToken: 'fake-token' });
    const client = new JmapClient(auth);
    mock.method(client, 'getSession', async () => SESSION_WITH_UPLOAD);
    return client;
  }

  it('POSTs to the substituted uploadUrl with Content-Type and refuses to follow redirects', async () => {
    const client = makeUploadClient();
    const fetchMock = mock.method(globalThis, 'fetch', async () => new Response(
      JSON.stringify({ blobId: 'B1', type: 'text/plain', size: 5 }), { status: 200 },
    ));
    try {
      const out = await client.uploadBlob(Buffer.from('hello'), 'text/plain');
      assert.equal(out.blobId, 'B1');
      const [url, opts] = callArguments(fetchMock) as [string, any];
      assert.equal(url, `https://api.fastmail.com/jmap/upload/${ACCOUNT_ID}/`);
      assert.equal(opts.method, 'POST');
      assert.equal(opts.headers['Content-Type'], 'text/plain');
      // The request carries the bearer token, so a 3xx must fail rather than replay it
      // to whatever host the redirect names.
      assert.equal(opts.redirect, 'error');
    } finally {
      fetchMock.mock.restore();
    }
  });

  it('rejects payloads above the advertised maxSizeUpload before any network call', async () => {
    const client = makeUploadClient();
    const fetchMock = mock.method(globalThis, 'fetch', async () => { throw new Error('should not fetch'); });
    try {
      await assert.rejects(
        () => client.uploadBlob(Buffer.alloc(2048), 'application/octet-stream'),
        /upload limit/,
      );
      assert.equal(fetchMock.mock.calls.length, 0);
    } finally {
      fetchMock.mock.restore();
    }
  });
});
