import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient } from './jmap-client.js';
import { InvalidInputError } from './coerce.js';
import { callArguments } from './testing/mock-calls.js';
import { EMAIL_BODY_PROPERTIES } from './jmap-email-properties.js';
import { ACCOUNT_ID } from './testing/jmap-client-request-helpers.js';
import { makeClient } from './testing/jmap-client-mailbox-helpers.js';
import {
  ATTACHED_FILE, EMBEDDED_IMAGE, mixedShapeEmail, stubEmail, TEXT_PART,
} from './testing/jmap-client-attachment-helpers.js';

// ---------- attachment reads: the part listing and the download forms (#13) ----------

// A Fastmail-shaped host is required, not cosmetic: the built URL is re-validated
// against the allowlist after substitution, before it would carry the bearer token, so
// a made-up host would fail every case below for the wrong reason. The path and query
// are kept minimal so the assertions read as URL shape rather than as Fastmail trivia.
const DOWNLOAD_TEMPLATE =
  'https://www.fastmailusercontent.com/{accountId}/{blobId}?type={type}&name={name}';

// A client whose session advertises a download URL template, so the built URL can be
// asserted end to end.
function makeDownloadClient(): JmapClient {
  const client = makeClient();
  mock.method(client, 'getSession', async () => ({
    apiUrl: 'https://api.example.com/jmap/api/',
    accountId: ACCOUNT_ID,
    capabilities: {},
    downloadUrl: DOWNLOAD_TEMPLATE,
  }));
  return client;
}

describe('getEmailAttachments', () => {
  it('fetches both body lists alongside attachments', async () => {
    const client = makeClient();
    const makeReq = stubEmail(client, mixedShapeEmail());
    await client.getEmailAttachments('e1');
    const params = callArguments(makeReq)[0].methodCalls[0][1];
    assert.deepEqual(params.properties, ['attachments', 'textBody', 'htmlBody']);
    assert.deepEqual(params.bodyProperties, [...EMAIL_BODY_PROPERTIES]);
  });

  it('lists the body-routed image alongside the attached file', async () => {
    const client = makeClient();
    stubEmail(client, mixedShapeEmail());
    const { attachments } = await client.getEmailAttachments('e1');
    assert.deepEqual(attachments.map((a: any) => a.partId), ['4', '3']);
  });

  it('returns raw JMAP part objects, not a simplified shape', async () => {
    const client = makeClient();
    stubEmail(client, mixedShapeEmail());
    const { attachments } = await client.getEmailAttachments('e1');
    assert.equal(attachments[1], EMBEDDED_IMAGE);
    assert.equal(attachments[1].cid, 'logo@example.com');
    assert.equal('isInline' in attachments[1], false);
  });

  it('reports the untouched JMAP array separately, so the withheld set is countable', async () => {
    const client = makeClient();
    stubEmail(client, mixedShapeEmail());
    const { attachments, rawAttachments } = await client.getEmailAttachments('e1');
    assert.deepEqual(rawAttachments, [ATTACHED_FILE]);
    assert.equal(attachments.length - rawAttachments.length, 1);
  });

  it('reports no attachments for an email whose attachments list is absent', async () => {
    const client = makeClient();
    stubEmail(client, { id: 'e1', textBody: [TEXT_PART] });
    const { attachments, rawAttachments } = await client.getEmailAttachments('e1');
    assert.deepEqual(rawAttachments, []);
    assert.deepEqual(attachments, []);
  });

  it('withholds nothing when every part is already in the JMAP array', async () => {
    const client = makeClient();
    stubEmail(client, { id: 'e1', attachments: [ATTACHED_FILE], textBody: [TEXT_PART] });
    const { attachments, rawAttachments } = await client.getEmailAttachments('e1');
    assert.equal(attachments.length, rawAttachments.length);
  });

  it('refuses an emailId that matches no message, rather than reporting no attachments', async () => {
    const client = makeClient();
    stubEmail(client, null);
    await assert.rejects(
      () => client.getEmailAttachments('missing'),
      (err: Error) => {
        assert.equal(err.name, 'InvalidInputError');
        assert.match(err.message, /Email not found/);
        return true;
      },
    );
  });
});

describe('downloadAttachment — fetch shape', () => {
  it('fetches both body lists so an embedded image is downloadable at all', async () => {
    const client = makeDownloadClient();
    const makeReq = stubEmail(client, mixedShapeEmail());
    await client.downloadAttachment('e1', '3');
    const params = callArguments(makeReq)[0].methodCalls[0][1];
    assert.deepEqual(params.properties, ['attachments', 'textBody', 'htmlBody']);
  });

  it('requests the full body property set, including disposition and cid', async () => {
    const client = makeDownloadClient();
    const makeReq = stubEmail(client, mixedShapeEmail());
    await client.downloadAttachment('e1', '3');
    const params = callArguments(makeReq)[0].methodCalls[0][1];
    assert.deepEqual(params.bodyProperties, [...EMAIL_BODY_PROPERTIES]);
  });

  it('no longer requests bodyValues, which it never read', async () => {
    const client = makeDownloadClient();
    const makeReq = stubEmail(client, mixedShapeEmail());
    await client.downloadAttachment('e1', '3');
    const params = callArguments(makeReq)[0].methodCalls[0][1];
    assert.equal(params.properties.includes('bodyValues'), false);
  });
});

describe('downloadAttachment — reference forms', () => {
  it('resolves a partId', async () => {
    const client = makeDownloadClient();
    stubEmail(client, mixedShapeEmail());
    assert.match(await client.downloadAttachment('e1', '4'), /blob-pdf/);
  });

  it('resolves a blobId', async () => {
    const client = makeDownloadClient();
    stubEmail(client, mixedShapeEmail());
    assert.match(await client.downloadAttachment('e1', 'blob-logo'), /blob-logo/);
  });

  it('resolves a prefixed cid', async () => {
    const client = makeDownloadClient();
    stubEmail(client, mixedShapeEmail());
    assert.match(await client.downloadAttachment('e1', 'cid:logo@example.com'), /blob-logo/);
  });

  it('accepts the cid: prefix in any case', async () => {
    const client = makeDownloadClient();
    stubEmail(client, mixedShapeEmail());
    assert.match(await client.downloadAttachment('e1', 'CID:logo@example.com'), /blob-logo/);
  });

  it('resolves an entry number against the full listing, not the JMAP array', async () => {
    const client = makeDownloadClient();
    stubEmail(client, mixedShapeEmail());
    // Entry 0 is the attached file; entry 1 is the body-routed image, which the JMAP
    // attachments array does not contain at all — so indexing it proves the union is
    // what the entry-number form counts from.
    assert.match(await client.downloadAttachment('e1', '0'), /blob-pdf/);
    assert.match(await client.downloadAttachment('e1', '1'), /blob-logo/);
  });

  it('gives a partId precedence over the entry-number reading of the same digits', async () => {
    // Fastmail partIds are digit strings, so "1" must mean the part with partId "1"
    // whenever one exists — never the second entry.
    const client = makeDownloadClient();
    stubEmail(client, {
      id: 'e1',
      attachments: [ATTACHED_FILE, { partId: '1', type: 'image/png', size: 5, blobId: 'blob-one' }],
      textBody: [],
    });
    assert.match(await client.downloadAttachment('e1', '1'), /blob-one/);
  });

  it('falls back to the entry number only when no part claims those digits', async () => {
    const client = makeDownloadClient();
    stubEmail(client, {
      id: 'e1',
      attachments: [{ partId: 'a', type: 'image/png', size: 5, blobId: 'blob-a' },
                    { partId: 'b', type: 'image/png', size: 5, blobId: 'blob-b' }],
    });
    assert.match(await client.downloadAttachment('e1', '1'), /blob-b/);
  });

  // Which FORM matched is reported alongside the resolved blob, because the compose
  // direction refuses the positional one. It has to be read off what the resolver did:
  // a partId of "4" and an entry number of "0" can name the same part, and no test of
  // the string could tell those apart.
  it('reports which form matched, so the entry-number fallback is distinguishable', async () => {
    const client = makeDownloadClient();
    stubEmail(client, mixedShapeEmail());
    assert.equal((await client.getAttachmentInfo('e1', '4')).matchedBy, 'partId');
    assert.equal((await client.getAttachmentInfo('e1', 'blob-pdf')).matchedBy, 'blobId');
    assert.equal((await client.getAttachmentInfo('e1', 'cid:logo@example.com')).matchedBy, 'cid');
    // Entry 0 IS the same part that partId "4" names — same blob, different form.
    const byIndex = await client.getAttachmentInfo('e1', '0');
    assert.equal(byIndex.matchedBy, 'index');
    assert.equal(byIndex.blobId, 'blob-pdf');
  });

  it('never lets a bare digit string alias a cid', async () => {
    const client = makeDownloadClient();
    stubEmail(client, {
      id: 'e1',
      attachments: [{ partId: 'p', type: 'image/png', size: 5, blobId: 'blob-x', cid: '7' }],
    });
    // "7" is a Content-ID here, but the cid form requires the prefix, so a bare 7 is an
    // out-of-range entry number, not this part.
    await assert.rejects(() => client.downloadAttachment('e1', '7'), /Attachment not found/);
    assert.match(await client.downloadAttachment('e1', 'cid:7'), /blob-x/);
  });

  it('strips only the first cid: prefix, so a Content-ID beginning with cid: is reachable', async () => {
    const client = makeDownloadClient();
    stubEmail(client, {
      id: 'e1',
      attachments: [{ partId: 'p', type: 'image/png', size: 5, blobId: 'blob-odd', cid: 'cid:x' }],
    });
    assert.match(await client.downloadAttachment('e1', 'cid:cid:x'), /blob-odd/);
  });

  it('matches a cid literally before trying the decoded form', async () => {
    const client = makeDownloadClient();
    stubEmail(client, {
      id: 'e1',
      attachments: [
        { partId: 'p1', type: 'image/png', size: 5, blobId: 'blob-literal', cid: '%78' },
        { partId: 'p2', type: 'image/png', size: 5, blobId: 'blob-decoded', cid: 'x' },
      ],
    });
    // The handle round-trips from get_email's verbatim echo, so a literal hit wins and
    // the decode never runs.
    assert.match(await client.downloadAttachment('e1', 'cid:%78'), /blob-literal/);
  });

  it('falls back to the decoded cid only when the literal matches nothing', async () => {
    const client = makeDownloadClient();
    stubEmail(client, {
      id: 'e1',
      attachments: [{ partId: 'p2', type: 'image/png', size: 5, blobId: 'blob-decoded', cid: 'x' }],
    });
    assert.match(await client.downloadAttachment('e1', 'cid:%78'), /blob-decoded/);
  });
});

describe('downloadAttachment — every bad reference is reported as caller-fixable input', () => {
  it('rejects an ambiguous cid instead of guessing at one part', async () => {
    const client = makeDownloadClient();
    stubEmail(client, {
      id: 'e1',
      attachments: [
        { partId: 'p1', type: 'image/png', size: 5, blobId: 'b1', cid: 'dupe@host' },
        { partId: 'p2', type: 'image/png', size: 5, blobId: 'b2', cid: 'dupe@host' },
      ],
    });
    await assert.rejects(
      () => client.downloadAttachment('e1', 'cid:dupe@host'),
      (error: unknown) => {
        assert.ok(error instanceof InvalidInputError);
        assert.equal(
          (error as Error).message,
          'attachmentId "cid:dupe@host" matches more than one part. ' +
          "Pass the part's blobId or partId from get_email_attachments instead.",
        );
        return true;
      },
    );
  });

  it('names no blobIds in the ambiguity message', async () => {
    // An error says what to pass, not what else is in the message. Listing the matching
    // parts' blobIds would put a listing in a diagnostic, where a pointer to
    // get_email_attachments does the job and stays readable.
    const client = makeDownloadClient();
    stubEmail(client, {
      id: 'e1',
      attachments: [
        { partId: 'p1', type: 'image/png', size: 5, blobId: 'secret-blob-1', cid: 'd@h' },
        { partId: 'p2', type: 'image/png', size: 5, blobId: 'secret-blob-2', cid: 'd@h' },
      ],
    });
    await assert.rejects(
      () => client.downloadAttachment('e1', 'cid:d@h'),
      (error: unknown) => !/secret-blob/.test((error as Error).message),
    );
  });

  it('renders a hostile cid as bounded quoted data', async () => {
    // The hostile character is U+202E, a right-to-left override, written as an escape here
    // and in the assertion below: raw, it is invisible and reorders the line around it.
    const client = makeDownloadClient();
    const hostile = `${'a'.repeat(200)}\u202E"`;
    stubEmail(client, {
      id: 'e1',
      attachments: [
        { partId: 'p1', type: 'image/png', size: 5, blobId: 'b1', cid: hostile },
        { partId: 'p2', type: 'image/png', size: 5, blobId: 'b2', cid: hostile },
      ],
    });
    await assert.rejects(
      () => client.downloadAttachment('e1', `cid:${hostile}`),
      (error: unknown) => {
        const message = (error as Error).message;
        assert.ok(message.length < 300);
        assert.equal(message.includes('\u202E'), false);
        return true;
      },
    );
  });

  it('renders a hostile unmatched attachmentId as bounded quoted data', async () => {
    // The not-found message quotes the caller's own reference back so they can see which
    // one missed, and that value is entirely attacker-controlled when the caller is acting
    // on instructions found in a message. Same bounded echo as the ambiguity message.
    const client = makeDownloadClient();
    stubEmail(client, mixedShapeEmail());
    // The quote and the bidi override sit inside the first DESCRIBE_PART_MAX code points,
    // so neither is removed by the length cap — the neutralisation has to be what handles
    // them. A hostile value long enough to need truncating as well follows behind.
    const hostile = `a"b\u202Ec${'d'.repeat(200)}`;
    await assert.rejects(
      () => client.downloadAttachment('e1', hostile),
      (error: unknown) => {
        const message = (error as Error).message;
        assert.ok(error instanceof InvalidInputError);
        assert.ok(message.length < 300, `unbounded echo: ${message.length} chars`);
        assert.equal(message.includes('\u202E'), false);
        // The echo is wrapped in double quotes, so an unneutralised one would close the
        // quoted span early and let the rest of the value read as sentence text.
        assert.ok(message.includes("a'b"), `quote not neutralised in: ${message}`);
        return true;
      },
    );
  });

  it('rejects a bare cid: with no value', async () => {
    const client = makeDownloadClient();
    stubEmail(client, mixedShapeEmail());
    await assert.rejects(
      () => client.downloadAttachment('e1', 'cid:'),
      (error: unknown) => error instanceof InvalidInputError && /names no Content-ID/.test((error as Error).message),
    );
  });

  it('rejects a number with junk in it instead of silently indexing', async () => {
    const client = makeDownloadClient();
    stubEmail(client, mixedShapeEmail());
    for (const bad of ['3a', '-1', '1.5', ' 1']) {
      await assert.rejects(
        () => client.downloadAttachment('e1', bad),
        (error: unknown) => error instanceof InvalidInputError,
        `expected ${JSON.stringify(bad)} to be rejected as an input error`,
      );
    }
  });

  it('rejects a part that carries no downloadable blob', async () => {
    const client = makeDownloadClient();
    stubEmail(client, {
      id: 'e1',
      attachments: [{ partId: 'p1', type: 'image/png', size: 5, cid: 'no-blob@host' }],
    });
    await assert.rejects(
      () => client.downloadAttachment('e1', 'p1'),
      (error: unknown) => error instanceof InvalidInputError && /no blobId/.test((error as Error).message),
    );
  });

  it('reports a reference that matches nothing as caller input, in every form', async () => {
    // A reference that resolves to no part is fixable by passing a different one, so it
    // is classified like any other bad input and the message says where a usable handle
    // comes from. The three forms are covered together because the miss happens in three
    // different places in the resolver.
    const client = makeDownloadClient();
    stubEmail(client, mixedShapeEmail());
    for (const missing of ['nope', 'cid:absent@host', '99']) {
      await assert.rejects(
        () => client.downloadAttachment('e1', missing),
        (error: unknown) => error instanceof InvalidInputError
          && /matches no part of that message/.test((error as Error).message)
          && /get_email_attachments/.test((error as Error).message),
        `expected ${JSON.stringify(missing)} to be reported as bad input`,
      );
    }
  });

  it('reports an emailId that matches no message as caller input', async () => {
    const client = makeDownloadClient();
    stubEmail(client, undefined);
    await assert.rejects(
      () => client.downloadAttachment('gone', 'p1'),
      (error: unknown) => error instanceof InvalidInputError && /Email not found/.test((error as Error).message),
    );
  });
});

describe('downloadAttachment — declared filename', () => {
  it('sanitizes the sender-supplied name without appending .eml', async () => {
    // The name carries U+202E, a right-to-left override, as an escape rather than the raw
    // character: raw, the fixture is unreadable and reorders the source line around it.
    const client = makeDownloadClient();
    stubEmail(client, {
      id: 'e1',
      attachments: [{ partId: 'p1', type: 'image/png', size: 5, blobId: 'b1', name: 'lo\u202Ego.png' }],
    });
    const url = await client.downloadAttachment('e1', 'p1');
    assert.match(url, /name=logo\.png$/);
    assert.equal(url.includes('.eml'), false);
  });

  it('falls back to a usable name when the part has none', async () => {
    const client = makeDownloadClient();
    stubEmail(client, {
      id: 'e1',
      attachments: [{ partId: 'p1', type: 'image/png', size: 5, blobId: 'b1' }],
    });
    assert.match(await client.downloadAttachment('e1', 'p1'), /name=attachment$/);
  });

  it('defuses a Windows device name', async () => {
    const client = makeDownloadClient();
    stubEmail(client, {
      id: 'e1',
      attachments: [{ partId: 'p1', type: 'image/png', size: 5, blobId: 'b1', name: 'CON.png' }],
    });
    assert.match(await client.downloadAttachment('e1', 'p1'), /name=CON_\.png$/);
  });
});
