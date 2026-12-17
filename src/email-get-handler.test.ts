import { describe, it, mock } from 'node:test';
import assert from 'node:assert/strict';
import { getEmailTool } from './email-get-handler.js';
import type { EmailGetClient } from './email-get-handler.js';
import { InvalidInputError, toolJson } from './coerce.js';
import { callArguments } from './testing/mock-calls.js';
import { fakeMemoAccess } from './testing/memo-access.js';

const QUOTED_BODY = 'Thanks, that works.\n\n> Can you make Tuesday?\n> It is the only free slot.\n';

function message(overrides: Record<string, any> = {}): any {
  return {
    id: 'M1',
    threadId: 'T1',
    subject: 'Tuesday',
    from: [{ name: 'Ann', email: 'ann@example.com' }],
    to: [{ email: 'bob@example.com' }],
    receivedAt: '2026-03-02T09:00:00Z',
    keywords: { $seen: true },
    textBody: [{ partId: 't1', type: 'text/plain' }],
    htmlBody: [{ partId: 'h1', type: 'text/html' }],
    bodyValues: { t1: { value: QUOTED_BODY }, h1: { value: '<p>Thanks, that works.</p>' } },
    ...overrides,
  };
}

// Text-only, so a default read shows the whole body and can be issued a hash.
const draft = () => message({ keywords: { $draft: true }, htmlBody: [], bodyValues: { t1: { value: QUOTED_BODY } } });

function stubClient(email: any = message(), memos = fakeMemoAccess()) {
  const getEmailById = mock.fn(async (_id: string) => email);
  return { client: { getEmailById, memoAccess: memos.memoAccess } satisfies EmailGetClient, getEmailById, memos };
}

async function read(args: any, email?: any): Promise<Record<string, any>> {
  const { client } = stubClient(email);
  const content = await getEmailTool(args, client);
  assert.equal(content.length, 1);
  return JSON.parse(content[0].text);
}

async function assertRefusedBeforeFetch(args: any, pattern: RegExp) {
  const { client, getEmailById } = stubClient();
  await assert.rejects(
    () => getEmailTool(args, client),
    (err: Error) => err instanceof InvalidInputError && pattern.test(err.message),
  );
  assert.equal(getEmailById.mock.callCount(), 0, 'the refusal must come before the fetch');
}

describe('getEmailTool', () => {
  it('refuses a missing emailId before the fetch', async () => {
    await assertRefusedBeforeFetch({}, /^emailId is required$/);
  });

  it('fetches the message the caller named', async () => {
    const { client, getEmailById } = stubClient();
    await getEmailTool({ emailId: 'M1' }, client);
    assert.equal(callArguments(getEmailById)[0], 'M1');
  });

  it('returns the simplified message by default: text body, no HTML body', async () => {
    const result = await read({ emailId: 'M1' });
    assert.equal(result.bodyText, QUOTED_BODY);
    assert.equal(result.bodyHtml, undefined);
    assert.equal(result.bodyValues, undefined);
  });

  it('returns the fetched JMAP object unchanged under raw', async () => {
    const email = draft();
    const { client } = stubClient(email);
    const content = await getEmailTool({ emailId: 'M1', raw: true }, client);
    assert.equal(content[0].text, toolJson(email));
  });

  it('adds the HTML body under verbose', async () => {
    const result = await read({ emailId: 'M1', verbose: true });
    assert.equal(result.bodyHtml, '<p>Thanks, that works.</p>');
  });

  it('reads a stringified "false" verbose as false', async () => {
    const result = await read({ emailId: 'M1', verbose: 'false' });
    assert.equal(result.bodyHtml, undefined);
  });

  it('projects the simplified message onto fields', async () => {
    const result = await read({ emailId: 'M1', fields: ['subject'] });
    assert.deepEqual(result, { subject: 'Tuesday' });
  });

  it('turns on the HTML body when fields names bodyHtml, without verbose', async () => {
    const result = await read({ emailId: 'M1', fields: ['bodyHtml'] });
    assert.deepEqual(result, { bodyHtml: '<p>Thanks, that works.</p>' });
  });

  // RFC 8621 puts the text/html part in textBody when there is no text/plain alternative.
  const HTML = '<p>Thanks, that works.</p>';
  const htmlOnly = (overrides: Record<string, any> = {}) => message({
    textBody: [{ partId: 'h1', type: 'text/html', size: 2600 }],
    htmlBody: [{ partId: 'h1', type: 'text/html', size: 2600 }],
    bodyValues: { h1: { value: HTML } },
    ...overrides,
  });
  const imagesOnly = () => htmlOnly({ bodyValues: { h1: { value: '<img src="https://img.example/banner.png">' } } });
  const BLANK_SENTENCE =
    'The HTML has no readable text (it may hold only images or layout); read it with get_email fields:["bodyHtml"] (2600 bytes).';

  it('reads an HTML-only message as converted text by default, without the HTML (#250)', async () => {
    const result = await read({ emailId: 'M1' }, htmlOnly());
    assert.equal(result.bodyText, 'Thanks, that works.');
    assert.equal(result.bodyTextFromHtml, true);
    assert.equal(result.bodyHtmlSize, 2600);
    assert.equal(result.bodyHtml, undefined);
    assert.equal(result.bodyTextUnavailable, undefined);
  });

  it('carries bodyTextFromHtml and bodyHtmlSize with a projected bodyText', async () => {
    const result = await read({ emailId: 'M1', fields: ['bodyText'] }, htmlOnly());
    assert.deepEqual(result, { bodyText: 'Thanks, that works.', bodyTextFromHtml: true, bodyHtmlSize: 2600 });
  });

  it('returns the HTML alone when fields names only bodyHtml', async () => {
    const result = await read({ emailId: 'M1', fields: ['bodyHtml'] }, htmlOnly());
    assert.deepEqual(result, { bodyHtml: HTML });
  });

  it('returns both bodies, the flag and the size under verbose', async () => {
    const result = await read({ emailId: 'M1', verbose: true }, htmlOnly());
    assert.equal(result.bodyText, 'Thanks, that works.');
    assert.equal(result.bodyTextFromHtml, true);
    assert.equal(result.bodyHtml, HTML);
    assert.equal(result.bodyHtmlSize, 2600);
  });

  it('strips quoted history from the converted text', async () => {
    const quoted = '<p>Yes.</p><div>On Tue, A wrote:</div><blockquote type="cite"><p>Thursday?</p></blockquote>';
    const result = await read({ emailId: 'M1', stripQuoted: true }, htmlOnly({ bodyValues: { h1: { value: quoted } } }));
    assert.equal(result.bodyText, 'Yes.');
    assert.ok(result.quotedBytesStripped > 0);
  });

  it('says why when the HTML converts to nothing, with its size and without the HTML', async () => {
    const result = await read({ emailId: 'M1' }, imagesOnly());
    assert.equal(result.bodyText, undefined);
    assert.equal(result.bodyTextUnavailable, BLANK_SENTENCE);
    assert.equal(result.bodyHtmlSize, 2600);
    assert.equal(result.bodyHtml, undefined);
  });

  it('carries the reason and the size with a projected bodyText (#248)', async () => {
    const result = await read({ emailId: 'M1', fields: ['bodyText'] }, imagesOnly());
    assert.deepEqual(result, { bodyTextUnavailable: BLANK_SENTENCE, bodyHtmlSize: 2600 });
  });

  it('leaves an HTML-only draft unconverted, its HTML returned and the reason named', async () => {
    const result = await read({ emailId: 'M1' }, htmlOnly({ keywords: { $draft: true } }));
    assert.equal(result.bodyText, undefined);
    assert.equal(result.bodyTextFromHtml, undefined);
    assert.equal(result.bodyHtml, HTML);
    assert.equal(result.bodyTextUnavailable, 'This draft has no plain-text body; get_email returns its HTML.');
  });

  it('names a draft with neither a text nor an HTML body as having no body', async () => {
    const result = await read({ emailId: 'M1' }, message({ keywords: { $draft: true }, textBody: [], htmlBody: [], bodyValues: {} }));
    assert.equal(result.bodyTextUnavailable, 'This message has no text or HTML body.');
  });

  it('names a message with no text and no HTML body', async () => {
    const result = await read({ emailId: 'M1' }, message({ textBody: [], htmlBody: [], bodyValues: {} }));
    assert.equal(result.bodyTextUnavailable, 'This message has no text or HTML body.');
  });

  it('does not flag bodyTextUnavailable on a message with a plain-text body', async () => {
    const result = await read({ emailId: 'M1' });
    assert.equal(result.bodyTextUnavailable, undefined);
  });

  it('refuses fields with raw before the fetch', async () => {
    await assertRefusedBeforeFetch({ emailId: 'M1', raw: true, fields: ['subject'] }, /^fields cannot be combined with raw:true/);
  });

  it('strips quoted history from bodyText under stripQuoted', async () => {
    const result = await read({ emailId: 'M1', stripQuoted: true });
    assert.equal(result.bodyText, 'Thanks, that works.');
    assert.ok(result.quotedBytesStripped > 0, `quotedBytesStripped: ${result.quotedBytesStripped}`);
  });

  it('refuses stripQuoted with raw before the fetch', async () => {
    await assertRefusedBeforeFetch({ emailId: 'M1', raw: true, stripQuoted: true }, /^stripQuoted cannot be combined with raw/);
  });

  it('refuses fields before stripQuoted when both conflict with raw', async () => {
    await assertRefusedBeforeFetch(
      { emailId: 'M1', raw: true, fields: ['subject'], stripQuoted: true },
      /^fields cannot be combined with raw:true/,
    );
  });

  it('reads a stringified "false" raw as false, so stripQuoted is not refused', async () => {
    const result = await read({ emailId: 'M1', raw: 'false', stripQuoted: true });
    assert.equal(result.bodyText, 'Thanks, that works.');
  });

  it('attaches a draft body hash to a default draft read', async () => {
    const result = await read({ emailId: 'M1' }, draft());
    assert.match(result.bodyHash, /^bh1-/);
    assert.equal(result.bodyHashWithheld, undefined);
  });

  it('withholds the draft body hash, with the reason, when the read stripped quoted history', async () => {
    const result = await read({ emailId: 'M1', stripQuoted: true }, draft());
    assert.equal(result.bodyHash, undefined);
    assert.match(result.bodyHashWithheld, /stripped quoted history/);
  });

  it('attaches no body hash to a message that is not a draft', async () => {
    const result = await read({ emailId: 'M1' });
    assert.equal(result.bodyHash, undefined);
    assert.equal(result.bodyHashWithheld, undefined);
  });
});

describe('getEmailTool memo (#266)', () => {
  const withMemo = () => message({ blobId: 'B1', messageId: ['m1@example.invalid'], keywords: { $seen: true, $hasmemo: true } });
  const memo = () => fakeMemoAccess([{ id: 'N1', forId: 'M1', threadId: 'T1', blobId: 'B1', messageId: 'm1@example.invalid', text: 'Call Ann' }]);

  it('shows the memo of a $hasmemo message, with one lookup', async () => {
    const memos = memo();
    const { client } = stubClient(withMemo(), memos);
    assert.equal(JSON.parse((await getEmailTool({ emailId: 'M1' }, client))[0].text).memo, 'Call Ann');
    assert.equal(memos.calls.length, 3, 'the thread, its members, and the body');
  });

  it('looks nothing up under raw, or under fields that name no memo field', async () => {
    for (const args of [{ raw: true }, { fields: ['subject'] }]) {
      const memos = memo();
      const { client } = stubClient(withMemo(), memos);
      const text = (await getEmailTool({ emailId: 'M1', ...args }, client))[0].text;
      assert.equal(memos.calls.length, 0, JSON.stringify(args));
      assert.doesNotMatch(text, /"memo(Unresolved)?"/);
    }
  });
});
