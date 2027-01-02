import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient } from './jmap-client.js';
import { FastmailAuth } from './auth.js';
import { callArguments } from './testing/mock-calls.js';
import { fillUrlTemplate } from './jmap-session.js';
import { validateFastmailUrl } from './url-validation.js';
import { ACCOUNT_ID } from './testing/jmap-client-request-helpers.js';
import { makeClient } from './testing/jmap-client-mailbox-helpers.js';
import { mixedShapeEmail, stubEmail } from './testing/jmap-client-attachment-helpers.js';

// ---------- download URL: the allowlist check that runs AFTER substitution ----------

// Both the download URL template and the values spliced into it come from the session,
// so a session can be allowlisted as a template and off-allowlist once substituted. Here
// the account id lands in the userinfo position and closes the authority early with a
// '/', which moves the effective host to one the allowlist rejects. Checking the template
// at session time sees nothing wrong with this; only re-checking the finished URL does.
const SPLICING_DOWNLOAD_TEMPLATE =
  'https://{accountId}@www.fastmailusercontent.com/{blobId}?type={type}&name={name}';

const SPLICING_ACCOUNT_ID = 'attacker.example.com/';

function makeSplicingDownloadClient(): JmapClient {
  const client = makeClient();
  mock.method(client, 'getSession', async () => ({
    apiUrl: 'https://api.example.com/jmap/api/',
    accountId: SPLICING_ACCOUNT_ID,
    capabilities: {},
    downloadUrl: SPLICING_DOWNLOAD_TEMPLATE,
  }));
  return client;
}

describe('downloadAttachment — the URL is re-validated after substitution', () => {
  it('finds nothing wrong with the template on its own', () => {
    // The premise the other two cases rest on: a check that only ever saw the template
    // would pass this session through, because the template's host is allowlisted.
    const parsed = validateFastmailUrl(SPLICING_DOWNLOAD_TEMPLATE, 'downloadUrl');
    assert.equal(parsed.hostname, 'www.fastmailusercontent.com');
  });

  it('refuses a substituted URL whose real host is off the allowlist', async () => {
    const client = makeSplicingDownloadClient();
    stubEmail(client, mixedShapeEmail());
    await assert.rejects(
      () => client.downloadAttachment('e1', '4'),
      (error: unknown) => {
        assert.match(
          (error as Error).message,
          /downloadUrl host "attacker\.example\.com" is not in the Fastmail allowlist/,
        );
        return true;
      },
    );
  });

  it('makes no request at all, so the bearer token never reaches that host', async () => {
    // The whole point of the check is where it lands: before the token-bearing fetch,
    // not on its response.
    const client = makeSplicingDownloadClient();
    stubEmail(client, mixedShapeEmail());
    const fetchMock = mock.method(globalThis, 'fetch', async () => new Response('bytes', { status: 200 }));
    try {
      await assert.rejects(
        () => client.fetchAttachmentBuffer('e1', '4'),
        /not in the Fastmail allowlist/,
      );
      assert.equal(fetchMock.mock.calls.length, 0);
    } finally {
      fetchMock.mock.restore();
    }
  });
});

// ---------- URL templates: values are inserted literally ----------

// Every sequence String.prototype.replace treats specially inside a *string* replacement:
// the whole match, the text before it, the text after it, a numbered group, and an
// escaped dollar. Substituted with a string replacement, each of these would splice part
// of the template back into the URL instead of the value; substituted literally, they
// come out exactly as written. Both the templates and the values arrive from the session,
// so this is what a hostile or compromised server would reach for.
const DOLLAR_SPLICE = "a$&b$`c$'d$1e$$f";

describe('fillUrlTemplate', () => {
  it('inserts a value containing replacement-pattern sequences verbatim', () => {
    assert.equal(
      fillUrlTemplate('https://host.example/{a}/end', { '{a}': DOLLAR_SPLICE }),
      `https://host.example/${DOLLAR_SPLICE}/end`,
    );
  });

  it('fills every named slot, leaving unnamed ones untouched', () => {
    assert.equal(
      fillUrlTemplate('https://host.example/{a}/{b}?x={c}', { '{a}': '1', '{b}': '2' }),
      'https://host.example/1/2?x={c}',
    );
  });

  it('does not re-substitute a placeholder that a value introduced', () => {
    // A value naming a slot must stay data: filling {a} with the literal text "{b}"
    // leaves that text in the URL, and does not consume {b}'s own value on the way.
    assert.equal(
      fillUrlTemplate('https://host.example/{a}/{b}', { '{a}': '{b}', '{b}': 'real' }),
      'https://host.example/{b}/real',
    );
  });
});

describe('download and upload URLs are built with literal substitution', () => {
  // An allowlisted template with all four slots, so one assertion covers the raw
  // substitutions (accountId, blobId) and the percent-encoded ones (type, name).
  const TEMPLATE =
    'https://www.fastmailusercontent.com/{accountId}/{blobId}?type={type}&name={name}';

  function clientWithTemplate(): JmapClient {
    const client = makeClient();
    mock.method(client, 'getSession', async () => ({
      apiUrl: 'https://api.example.com/jmap/api/',
      accountId: ACCOUNT_ID,
      capabilities: {},
      downloadUrl: TEMPLATE,
    }));
    return client;
  }

  it('builds the exact download URL for a blobId, type and name full of dollar sequences', async () => {
    const client = clientWithTemplate();
    stubEmail(client, {
      id: 'e1',
      attachments: [{
        partId: 'p1',
        type: `image/${DOLLAR_SPLICE}`,
        size: 5,
        blobId: DOLLAR_SPLICE,
        name: `${DOLLAR_SPLICE}.png`,
      }],
    });

    // Asserted as exact bytes, not as "it parsed" or "it validated": a spliced URL still
    // parses and still passes the host allowlist, so only the string shows the bug.
    // blobId is inserted raw; type and name are percent-encoded, which turns every '$'
    // into %24 and makes them inert regardless.
    assert.equal(
      await client.downloadAttachment('e1', 'p1'),
      "https://www.fastmailusercontent.com/acct-123/a$&b$`c$'d$1e$$f"
        + "?type=image%2Fa%24%26b%24%60c%24'd%241e%24%24f"
        + "&name=a%24%26b%24%60c%24'd%241e%24%24f.png",
    );
  });

  it('builds the exact upload URL for an accountId full of dollar sequences', async () => {
    const auth = new FastmailAuth({ apiToken: 'fake-token' });
    const client = new JmapClient(auth);
    mock.method(client, 'getSession', async () => ({
      apiUrl: 'https://api.example.com/jmap/api/',
      accountId: DOLLAR_SPLICE,
      capabilities: {},
      uploadUrl: 'https://api.fastmail.com/jmap/upload/{accountId}/',
    }));

    const fetchMock = mock.method(globalThis, 'fetch', async () => new Response(
      JSON.stringify({ blobId: 'B1', type: 'text/plain', size: 5 }), { status: 200 },
    ));
    try {
      await client.uploadBlob(Buffer.from('hello'), 'text/plain');
      const [url] = callArguments(fetchMock) as [string, any];
      assert.equal(url, "https://api.fastmail.com/jmap/upload/a$&b$`c$'d$1e$$f/");
    } finally {
      fetchMock.mock.restore();
    }
  });

  it('still re-validates the finished URL, which literal substitution does not replace', async () => {
    // Literal insertion stops the template from leaking into the URL; it does not stop a
    // value from damaging the URL. The origin check after substitution remains the
    // control that catches that.
    const client = makeSplicingDownloadClient();
    stubEmail(client, mixedShapeEmail());
    await assert.rejects(
      () => client.downloadAttachment('e1', '4'),
      /not in the Fastmail allowlist/,
    );
  });
});
