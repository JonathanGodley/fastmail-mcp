import { describe, it, beforeEach, mock } from 'node:test';
import assert from 'node:assert/strict';
import { JmapClient } from './jmap-client.js';
import { hashOf, makeClient } from './testing/jmap-client-draft-helpers.js';
import {
  createdDraft, DUAL_REPLY, HTML_ONLY_REPLY, mockBodyEdit, REPLY_BASE, SIGNING_IDENTITY,
} from './testing/jmap-client-draft-body-helpers.js';

describe('updateDraft', () => {
  let client: JmapClient;

  beforeEach(() => {
    client = makeClient();
  });

  // -- a {{…}} spelling that expands to nothing --
  // edit_draft stores the body as written, so a mistyped token ships with its braces showing.
  // Reported here as the compose tool reports them on its receipt; the caller is likelier to
  // mistype one here, because it is hand-editing an existing body.

  it('reports a {{…}} spelling this edit introduced, which is not a token and ships as written', async () => {
    const makeReq = mockBodyEdit(client, HTML_ONLY_REPLY);
    const body = '<p>Thanks.</p><p>{{sig}}</p>';
    const result = await client.updateDraft('draft-1', { htmlBody: body, bodyHash: hashOf(HTML_ONLY_REPLY) });
    assert.equal(createdDraft(makeReq).bodyValues.html.value, body);
    const note = result.notes?.find((n) => /\{\{sig\}\}/.test(n));
    assert.ok(note, `expected a note naming {{sig}}, got ${JSON.stringify(result.notes)}`);
    assert.match(note!, /stored as written/);
  });

  // The count in the sentence and the list beside it must count the SAME thing. One typo
  // written twice is one spelling to fix, and a note saying "2 … ("{{sig}}")" sends the
  // caller hunting for a second spelling that is not there.
  it('counts one repeated spelling once, within a single part', async () => {
    mockBodyEdit(client, HTML_ONLY_REPLY);
    const result = await client.updateDraft('draft-1', {
      htmlBody: '<p>{{sig}}</p><p>{{sig}}</p>', bodyHash: hashOf(HTML_ONLY_REPLY),
    });
    const note = result.notes?.find((n) => /\{\{sig\}\}/.test(n));
    assert.ok(note, `expected a note, got ${JSON.stringify(result.notes)}`);
    assert.match(note!, /carries 1 \{\{…\}\} spelling this edit added/);
    assert.equal(/and \d+ more/.test(note!), false, `implied more spellings than exist: ${note}`);
  });

  // ACROSS the two parts, which is the ordinary path: supplying both bodies means writing the
  // same typo twice, so this is the common case rather than an unusual one.
  it('counts one repeated spelling once, across both written parts', async () => {
    mockBodyEdit(client, DUAL_REPLY);
    const result = await client.updateDraft('draft-1', {
      htmlBody: '<p>{{sig}}</p>', textBody: '{{sig}}', bodyHash: hashOf(DUAL_REPLY),
    });
    const note = result.notes?.find((n) => /\{\{sig\}\}/.test(n));
    assert.ok(note, `expected a note, got ${JSON.stringify(result.notes)}`);
    assert.match(note!, /carries 1 \{\{…\}\} spelling this edit added/);
    assert.equal(/and \d+ more/.test(note!), false, `implied more spellings than exist: ${note}`);
  });

  // Two DIFFERENT spellings are two things to fix and must still count as two.
  it('counts two distinct spellings as two', async () => {
    mockBodyEdit(client, HTML_ONLY_REPLY);
    const result = await client.updateDraft('draft-1', {
      htmlBody: '<p>{{sig}}</p><p>{{quotes}}</p>', bodyHash: hashOf(HTML_ONLY_REPLY),
    });
    const note = result.notes?.find((n) => /\{\{sig\}\}/.test(n));
    assert.ok(note, `expected a note, got ${JSON.stringify(result.notes)}`);
    assert.match(note!, /carries 2 \{\{…\}\} spellings this edit added/);
    assert.match(note!, /\{\{quotes\}\}/);
  });

  // The flag expands {{signature}} and nothing else, so a mistyped spelling ships from a
  // flagged edit exactly as it does from an unflagged one and is reported on both.
  it('reports the spelling on a flagged edit too', async () => {
    mock.method(client, 'getIdentities', async () => [SIGNING_IDENTITY]);
    mockBodyEdit(client, HTML_ONLY_REPLY);
    const result = await client.updateDraft('draft-1', {
      htmlBody: '<p>{{signature}}</p><p>{{sig}}</p>',
      expandSignature: true, bodyHash: hashOf(HTML_ONLY_REPLY),
    });
    assert.ok(result.notes?.some((n) => /\{\{sig\}\}/.test(n)));
  });

  // COUNT-RISE, the rule that keeps this from nagging. A spelling already in the stored body
  // is text someone else wrote, handed back on every edit; reporting it would fire on every
  // edit of that draft forever and say nothing about what this call did.
  it('says nothing about a spelling the stored body already carried', async () => {
    const planted = { ...REPLY_BASE,
      textBody: [{ partId: 'h', type: 'text/html' }], htmlBody: [{ partId: 'h', type: 'text/html' }],
      bodyValues: { h: { value: '<p>hi</p><blockquote><p>{{sig}}</p></blockquote>' } } };
    mockBodyEdit(client, planted);
    const result = await client.updateDraft('draft-1', {
      htmlBody: '<p>hi, edited</p><blockquote><p>{{sig}}</p></blockquote>',
      bodyHash: hashOf(planted),
    });
    assert.equal(result.notes?.some((n) => /\{\{sig\}\}/.test(n)) ?? false, false);
  });

  // ...and a SECOND copy of that same spelling is this edit's doing, so the count rise is
  // reported even though the spelling itself is not new.
  it('reports a second copy of a spelling the stored body carried once', async () => {
    const planted = { ...REPLY_BASE,
      textBody: [{ partId: 'h', type: 'text/html' }], htmlBody: [{ partId: 'h', type: 'text/html' }],
      bodyValues: { h: { value: '<p>{{sig}}</p>' } } };
    mockBodyEdit(client, planted);
    const result = await client.updateDraft('draft-1', {
      htmlBody: '<p>{{sig}}</p><p>{{sig}}</p>', bodyHash: hashOf(planted),
    });
    assert.ok(result.notes?.some((n) => /\{\{sig\}\}/.test(n)));
  });

  // A near-miss is REPORTED here rather than refused, which is the opposite of draft_email.
  // The body may be a foreign one handed back, so a refusal keyed on its text could be
  // planted by the original's author and would recur on every edit of that draft.
  it('reports a near-miss spelling rather than refusing it', async () => {
    const makeReq = mockBodyEdit(client, HTML_ONLY_REPLY);
    const body = '<p>{{Signature}} goes here</p>';
    const result = await client.updateDraft('draft-1', { htmlBody: body, bodyHash: hashOf(HTML_ONLY_REPLY) });
    assert.equal(createdDraft(makeReq).bodyValues.html.value, body);
    assert.ok(result.notes?.some((n) => /\{\{Signature\}\}/.test(n)));
  });

  it('stores {{quote}} and {{forward}} as literal text and says so — this tool places no history', async () => {
    mockBodyEdit(client, HTML_ONLY_REPLY);
    const result = await client.updateDraft('draft-1', {
      htmlBody: '<p>see {{quote}} and {{forward}}</p>', bodyHash: hashOf(HTML_ONLY_REPLY),
    });
    assert.equal((result.notes ?? []).some((n) => /\{\{quote\}\} and \{\{forward\}\} were stored as written/.test(n)), true);
  });

  // The other direction, for both text-keyed notes above. A {{quote}} or a {{Signature}} the
  // STORED body already carried is text the original's author wrote, handed back on every
  // edit: reporting it says nothing about what this call did, cannot be acted on (the caller
  // does not own those words), and is plantable by whoever composed the original.

  it('says nothing about a history token the stored body already carried', async () => {
    const planted = { ...REPLY_BASE,
      textBody: [{ partId: 'h', type: 'text/html' }], htmlBody: [{ partId: 'h', type: 'text/html' }],
      bodyValues: { h: { value: '<p>hi</p><blockquote><p>see {{quote}}</p></blockquote>' } } };
    mockBodyEdit(client, planted);
    const result = await client.updateDraft('draft-1', {
      htmlBody: '<p>hi, edited</p><blockquote><p>see {{quote}}</p></blockquote>',
      bodyHash: hashOf(planted),
    });
    assert.equal((result.notes ?? []).some((n) => /\{\{quote\}\}/.test(n)), false);
  });

  it('still reports a history token this edit added beside one the body already had', async () => {
    const planted = { ...REPLY_BASE,
      textBody: [{ partId: 'h', type: 'text/html' }], htmlBody: [{ partId: 'h', type: 'text/html' }],
      bodyValues: { h: { value: '<p><blockquote>{{quote}}</blockquote></p>' } } };
    mockBodyEdit(client, planted);
    const result = await client.updateDraft('draft-1', {
      htmlBody: '<p>see {{forward}}</p><blockquote>{{quote}}</blockquote>', bodyHash: hashOf(planted),
    });
    const note = (result.notes ?? []).find((n) => /stored as written: those tokens expand/.test(n));
    assert.ok(note, `expected a history note, got ${JSON.stringify(result.notes)}`);
    // Only the one this edit introduced is named; the carried-over {{quote}} is not.
    assert.match(note!, /\{\{forward\}\} was stored as written/);
  });

  it('says nothing about a near-miss the stored body already carried', async () => {
    const planted = { ...REPLY_BASE,
      textBody: [{ partId: 'h', type: 'text/html' }], htmlBody: [{ partId: 'h', type: 'text/html' }],
      bodyValues: { h: { value: '<p>hi</p><blockquote><p>{{Signature}}</p></blockquote>' } } };
    mockBodyEdit(client, planted);
    const result = await client.updateDraft('draft-1', {
      htmlBody: '<p>hi, edited</p><blockquote><p>{{Signature}}</p></blockquote>',
      bodyHash: hashOf(planted),
    });
    assert.equal((result.notes ?? []).some((n) => /\{\{Signature\}\}/.test(n)), false);
  });

  it('still reports a second near-miss this edit added beside one the body already had', async () => {
    const planted = { ...REPLY_BASE,
      textBody: [{ partId: 'h', type: 'text/html' }], htmlBody: [{ partId: 'h', type: 'text/html' }],
      bodyValues: { h: { value: '<p>{{Signature}}</p>' } } };
    mockBodyEdit(client, planted);
    const result = await client.updateDraft('draft-1', {
      htmlBody: '<p>{{Signature}}</p><p>{{Signature}}</p>', bodyHash: hashOf(planted),
    });
    assert.ok((result.notes ?? []).some((n) => /\{\{Signature\}\}/.test(n)));
  });

  // -- one note per thing, not one per part --
  // The escape, near-miss and history notes name a token and never a part, so the same
  // spelling reaching them from both written bodies is the identical sentence twice, and
  // nothing downstream deduplicates the notes list.

  const notesMatching = (result: any, re: RegExp): string[] =>
    (result.notes ?? []).filter((n: string) => re.test(n));

  it('reports an escape written into both parts once', async () => {
    mockBodyEdit(client, DUAL_REPLY);
    const result = await client.updateDraft('draft-1', {
      htmlBody: String.raw`<p>write \{{signature}} here</p>`,
      textBody: String.raw`write \{{signature}} here`,
      bodyHash: hashOf(DUAL_REPLY),
    });
    assert.equal(notesMatching(result, /an escaped token spelling the stored body did not/).length, 1);
  });

  it('reports a near-miss written into both parts once', async () => {
    mockBodyEdit(client, DUAL_REPLY);
    const result = await client.updateDraft('draft-1', {
      htmlBody: '<p>{{Signature}} goes here</p>',
      textBody: '{{Signature}} goes here',
      bodyHash: hashOf(DUAL_REPLY),
    });
    assert.equal(notesMatching(result, /\{\{Signature\}\}/).length, 1);
  });

  it('reports a history token written into both parts once', async () => {
    mockBodyEdit(client, DUAL_REPLY);
    const result = await client.updateDraft('draft-1', {
      htmlBody: '<p>see {{quote}}</p>',
      textBody: 'see {{quote}}',
      bodyHash: hashOf(DUAL_REPLY),
    });
    assert.equal(notesMatching(result, /stored as written: those tokens expand/).length, 1);
  });

  // Deduplicating across parts must not silence a token that only ONE part introduced: two
  // different history tokens, one per body, are two things to say.
  it('still names a history token that only one of the two parts added', async () => {
    mockBodyEdit(client, DUAL_REPLY);
    const result = await client.updateDraft('draft-1', {
      htmlBody: '<p>see {{quote}}</p>',
      textBody: 'see {{forward}}',
      bodyHash: hashOf(DUAL_REPLY),
    });
    const named = notesMatching(result, /stored as written: those tokens expand/).join(' ');
    assert.match(named, /\{\{quote\}\}/);
    assert.match(named, /\{\{forward\}\}/);
  });

  it('leaves a {{quote}} in the body it stores rather than removing it', async () => {
    const makeReq = mockBodyEdit(client, HTML_ONLY_REPLY);
    const body = '<p>see {{quote}} here</p>';
    await client.updateDraft('draft-1', { htmlBody: body, bodyHash: hashOf(HTML_ONLY_REPLY) });
    assert.equal(createdDraft(makeReq).bodyValues.html.value, body);
  });
});
