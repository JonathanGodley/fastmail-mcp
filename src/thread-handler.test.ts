import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { readThread, assertThreadBodiesWithinCap, THREAD_BODY_BYTE_CAP } from './thread-handler.js';
import type { ThreadClient } from './thread-handler.js';
import { InvalidInputError } from './coerce.js';
import { fakeMemoAccess } from './testing/memo-access.js';

// A raw-JMAP-shaped thread message with a plain-text body, as Email/get returns it under
// includeBodies (text values fetched, html values deliberately not).
function makeEmail(id: string, text: string, over: any = {}) {
  return {
    id,
    subject: `Message ${id}`,
    from: [{ name: 'Alice Example', email: 'alice@example.com' }],
    receivedAt: '2026-06-15T03:29:02Z',
    textBody: [{ partId: `t-${id}`, type: 'text/plain' }],
    bodyValues: { [`t-${id}`]: { value: text } },
    keywords: { $seen: true },
    ...over,
  };
}

// An HTML-only message: its only body part is text/html. RFC 8621 puts that part on
// textBody too, so fetchTextBodyValues returns its value although html values are not asked for.
function makeHtmlOnlyEmail(id: string, html = '<p>Hello</p>', over: any = {}) {
  return {
    id,
    subject: `Message ${id}`,
    from: [{ email: 'alice@example.com' }],
    receivedAt: '2026-06-15T03:29:02Z',
    textBody: [{ partId: `h-${id}`, type: 'text/html', size: 900 }],
    htmlBody: [{ partId: `h-${id}`, type: 'text/html', size: 900 }],
    bodyValues: { [`h-${id}`]: { value: html } },
    keywords: { $seen: true },
    ...over,
  };
}

interface Call { threadId: string; includeDrafts?: boolean; includeBodies?: boolean; fetchMissingHtml?: boolean }

function makeClient(emails: any[], hiddenDraftCount = 0, memos = fakeMemoAccess()): { client: ThreadClient; calls: Call[] } {
  const calls: Call[] = [];
  const client: ThreadClient = {
    async getThread(threadId, includeDrafts, includeBodies, fetchMissingHtml) {
      calls.push({ threadId, includeDrafts, includeBodies, fetchMissingHtml });
      return { emails, hiddenDraftCount };
    },
    memoAccess: memos.memoAccess,
  };
  return { client, calls };
}

// The response is a JSON array plus (sometimes) a trailing note; parse just the JSON.
function parseMessages(text: string): any[] {
  return JSON.parse(text.split('\n\nNote:')[0]);
}

describe('readThread — flag wiring', () => {
  it('asks for no bodies by default', async () => {
    const { client, calls } = makeClient([makeEmail('e1', 'hello')]);
    const text = await readThread({ threadId: 't1' }, client);
    assert.deepEqual(calls, [{ threadId: 't1', includeDrafts: false, includeBodies: false, fetchMissingHtml: false }]);
    assert.equal(parseMessages(text)[0].bodyTextUnavailable, undefined);
  });

  it('passes includeBodies and includeDrafts through, coercing stringified booleans', async () => {
    const { client, calls } = makeClient([makeEmail('e1', 'hello')]);
    await readThread({ threadId: 't1', includeBodies: 'true', includeDrafts: 'true' }, client);
    assert.deepEqual(calls, [{ threadId: 't1', includeDrafts: true, includeBodies: true, fetchMissingHtml: true }]);
  });

  it('asks for missing HTML values only on the simplified read, so raw stays unmodified JMAP (#250)', async () => {
    const { client, calls } = makeClient([makeEmail('e1', 'hello')]);
    await readThread({ threadId: 't1', includeBodies: true, raw: true }, client);
    assert.equal(calls[0].fetchMissingHtml, false);
  });

  it('returns each message body under includeBodies', async () => {
    const { client } = makeClient([makeEmail('e1', 'first message'), makeEmail('e2', 'second message')]);
    const messages = parseMessages(await readThread({ threadId: 't1', includeBodies: true }, client));
    assert.deepEqual(messages.map((m: any) => m.bodyText), ['first message', 'second message']);
    // No strip requested, so no strip signal is emitted.
    assert.equal(messages[0].quotedBytesStripped, undefined);
  });
});

describe('readThread sentAt (#84)', () => {
  for (const includeBodies of [false, true]) {
    it(`returns sentAt with includeBodies ${includeBodies}`, async () => {
      const { client } = makeClient([makeEmail('e1', 'hello', { sentAt: '2026-06-15T03:28:00Z' })]);
      const [message] = parseMessages(await readThread({ threadId: 't1', includeBodies }, client));
      assert.equal(typeof message.sentAt, 'string');
    });
  }
});

describe('readThread — rejected flag combinations', () => {
  it('rejects stripQuoted with raw', async () => {
    const { client } = makeClient([makeEmail('e1', 'hello')]);
    await assert.rejects(
      () => readThread({ threadId: 't1', raw: true, includeBodies: true, stripQuoted: true }, client),
      (err: Error) => {
        assert.ok(err instanceof InvalidInputError);
        assert.match(err.message, /stripQuoted cannot be combined with raw/);
        return true;
      },
    );
  });

  it('rejects stripQuoted without includeBodies rather than letting it do nothing', async () => {
    const { client, calls } = makeClient([makeEmail('e1', 'hello')]);
    await assert.rejects(
      () => readThread({ threadId: 't1', stripQuoted: true }, client),
      (err: Error) => {
        assert.ok(err instanceof InvalidInputError);
        assert.match(err.message, /nothing to strip without includeBodies/);
        return true;
      },
    );
    assert.equal(calls.length, 0, 'must reject before fetching');
  });
});

describe('readThread — stripQuoted composition', () => {
  const quoted = (newText: string) =>
    `${newText}\n\nOn Mon, Jun 15, 2026, Alice wrote:\n> the whole earlier conversation\n> repeated again`;

  it('returns each message new text only, with a per-message signal', async () => {
    const { client } = makeClient([makeEmail('e1', quoted('First reply')), makeEmail('e2', quoted('Second reply'))]);
    const messages = parseMessages(
      await readThread({ threadId: 't1', includeBodies: true, stripQuoted: true }, client),
    );
    assert.deepEqual(messages.map((m: any) => m.bodyText), ['First reply', 'Second reply']);
    for (const m of messages) assert.ok(m.quotedBytesStripped > 0);
  });

  it('reports 0 for a message with no recognisable quote (body left verbatim)', async () => {
    const { client } = makeClient([makeEmail('e1', 'A short note with no quote.')]);
    const messages = parseMessages(
      await readThread({ threadId: 't1', includeBodies: true, stripQuoted: true }, client),
    );
    assert.equal(messages[0].bodyText, 'A short note with no quote.');
    assert.equal(messages[0].quotedBytesStripped, 0);
  });

  it('reads an HTML-only message as converted text, flagged, without the HTML (#250)', async () => {
    const { client } = makeClient([makeEmail('e1', 'plain'), makeHtmlOnlyEmail('e2')]);
    const messages = parseMessages(await readThread({ threadId: 't1', includeBodies: true }, client));
    assert.equal(messages[1].bodyText, 'Hello');
    assert.equal(messages[1].bodyTextFromHtml, true);
    assert.equal(messages[1].bodyHtmlSize, 900);
    assert.equal(messages[1].bodyHtml, undefined);
    assert.equal(messages[1].bodyTextUnavailable, undefined);
    assert.equal(messages[0].bodyTextFromHtml, undefined);
  });

  it('strips quoted history from the converted text', async () => {
    const quoted = '<p>Yes.</p><div>On Tue, A wrote:</div><blockquote type="cite"><p>Thursday?</p></blockquote>';
    const { client } = makeClient([makeHtmlOnlyEmail('e1', quoted)]);
    const messages = parseMessages(
      await readThread({ threadId: 't1', includeBodies: true, stripQuoted: true }, client),
    );
    assert.equal(messages[0].bodyText, 'Yes.');
    assert.ok(messages[0].quotedBytesStripped > 0);
  });

  it('says why when the HTML converts to nothing, with its size', async () => {
    const { client } = makeClient([makeHtmlOnlyEmail('e1', '<img src="https://img.example/banner.png">')]);
    const messages = parseMessages(
      await readThread({ threadId: 't1', includeBodies: true, stripQuoted: true }, client),
    );
    assert.equal(messages[0].bodyText, undefined);
    assert.equal(
      messages[0].bodyTextUnavailable,
      'The HTML has no readable text (it may hold only images or layout); read it with get_email fields:["bodyHtml"] (900 bytes).',
    );
    assert.equal(messages[0].bodyHtmlSize, 900);
    assert.equal(messages[0].quotedStripSkipped, 'no non-empty plain-text body to strip');
  });

  it('says the HTML could not be fetched when its value is still missing', async () => {
    // An empty text/plain alternative beside a text/html part whose value never arrived.
    const email = makeEmail('e1', '', {
      textBody: [{ partId: 't-e1', type: 'text/plain', size: 0 }],
      htmlBody: [{ partId: 'h-e1', type: 'text/html', size: 300 }],
    });
    const { client } = makeClient([email]);
    const messages = parseMessages(await readThread({ threadId: 't1', includeBodies: true }, client));
    assert.equal(
      messages[0].bodyTextUnavailable,
      'The HTML could not be fetched on this read; read this message with get_email.',
    );
  });

  it('drops a partly converted bodyText and its flag when one HTML part never arrived', async () => {
    // Two text/html parts, only one of which the thread read holds a value for.
    const email = makeEmail('e1', '', {
      textBody: [{ partId: 't-e1', type: 'text/plain', size: 0 }],
      htmlBody: [{ partId: 'h1-e1', type: 'text/html', size: 300 }, { partId: 'h2-e1', type: 'text/html', size: 200 }],
      bodyValues: { 't-e1': { value: '' }, 'h1-e1': { value: '<p>First half</p>' } },
    });
    const sentence = 'The HTML could not be fetched on this read; read this message with get_email.';
    for (const args of [{}, { stripQuoted: true }, { fields: ['bodyText'] }]) {
      const { client } = makeClient([email]);
      const [msg] = parseMessages(await readThread({ threadId: 't1', includeBodies: true, ...args }, client));
      const label = JSON.stringify(args);
      assert.equal(msg.bodyText, undefined, label);
      assert.equal(msg.bodyTextFromHtml, undefined, label);
      assert.equal(msg.bodyTextUnavailable, sentence, label);
      // The skip signal belongs to a stripQuoted read only.
      assert.equal(msg.quotedStripSkipped, 'stripQuoted' in args ? 'no non-empty plain-text body to strip' : undefined, label);
    }
  });

  it('drops a whitespace-only text/plain value and says the HTML could not be fetched', async () => {
    const email = makeEmail('e1', ' \n ', {
      textBody: [{ partId: 't-e1', type: 'text/plain', size: 3 }],
      htmlBody: [{ partId: 'h-e1', type: 'text/html', size: 300 }],
    });
    const { client } = makeClient([email]);
    const messages = parseMessages(
      await readThread({ threadId: 't1', includeBodies: true, stripQuoted: true }, client),
    );
    assert.equal(messages[0].bodyText, undefined);
    assert.equal(
      messages[0].bodyTextUnavailable,
      'The HTML could not be fetched on this read; read this message with get_email.',
    );
    assert.equal(messages[0].quotedBytesStripped, undefined);
    assert.equal(messages[0].quotedStripSkipped, 'no non-empty plain-text body to strip');
  });

  it('leaves an HTML-only draft unconverted and names the reason', async () => {
    const { client } = makeClient([makeHtmlOnlyEmail('e1', '<p>Hello</p>', { keywords: { $draft: true } })]);
    const messages = parseMessages(
      await readThread({ threadId: 't1', includeBodies: true, includeDrafts: true }, client),
    );
    assert.equal(messages[0].bodyText, undefined);
    assert.equal(messages[0].bodyHtml, undefined);
    assert.equal(messages[0].bodyTextUnavailable, 'This draft has no plain-text body; get_email returns its HTML.');
  });

  it('names a message with no text and no HTML body', async () => {
    const { client } = makeClient([makeEmail('e1', '', { textBody: [], htmlBody: [], bodyValues: {} })]);
    const messages = parseMessages(await readThread({ threadId: 't1', includeBodies: true }, client));
    assert.equal(messages[0].bodyTextUnavailable, 'This message has no text or HTML body.');
  });

  it('counts converted text toward the body cap', async () => {
    const { client } = makeClient([makeHtmlOnlyEmail('e1', `<p>${'x'.repeat(THREAD_BODY_BYTE_CAP + 10)}</p>`)]);
    await assert.rejects(
      () => readThread({ threadId: 't1', includeBodies: true }, client),
      (err: Error) => err instanceof InvalidInputError && /over the 100000-byte limit/.test(err.message),
    );
  });
});

describe('readThread — total body size cap', () => {
  const bigQuote = 'q'.repeat(60_000);
  const heavy = (id: string, newText: string) =>
    makeEmail(id, `${newText}\n\nOn Mon, Jun 15, 2026, Alice wrote:\n> ${bigQuote}`);

  it('errors instead of truncating, naming the largest messages and the remedy', async () => {
    const { client } = makeClient([heavy('e1', 'one'), heavy('e2', 'two')]);
    await assert.rejects(
      () => readThread({ threadId: 't1', includeBodies: true }, client),
      (err: Error) => {
        assert.ok(err instanceof InvalidInputError);
        assert.match(err.message, /over the 100000-byte limit/);
        assert.match(err.message, /stripQuoted:true/);
        assert.match(err.message, /Largest: e1 \(\d+ bytes\)/);
        return true;
      },
    );
  });

  it('measures what it is about to return, so stripQuoted brings the same thread under the cap', async () => {
    const { client } = makeClient([heavy('e1', 'one'), heavy('e2', 'two')]);
    const messages = parseMessages(
      await readThread({ threadId: 't1', includeBodies: true, stripQuoted: true }, client),
    );
    assert.deepEqual(messages.map((m: any) => m.bodyText), ['one', 'two']);
  });

  it('points an already-stripped over-cap thread at get_email instead of stripQuoted', async () => {
    const { client } = makeClient([makeEmail('e1', 'x'.repeat(120_000))]);
    await assert.rejects(
      () => readThread({ threadId: 't1', includeBodies: true, stripQuoted: true }, client),
      (err: Error) => {
        assert.match(err.message, /fetch these messages individually with get_email/);
        assert.doesNotMatch(err.message, /Retry with stripQuoted/);
        return true;
      },
    );
  });

  it('applies the cap on the raw path, with a remedy raw can actually run', async () => {
    // "Retry with stripQuoted:true" would be rejected outright on the raw path, so the
    // raw message has to say drop raw / fetch individually instead.
    const { client } = makeClient([makeEmail('e1', 'x'.repeat(120_000))]);
    await assert.rejects(
      () => readThread({ threadId: 't1', includeBodies: true, raw: true }, client),
      (err: Error) => {
        assert.ok(err instanceof InvalidInputError);
        assert.match(err.message, /over the 100000-byte limit/);
        assert.match(err.message, /drop raw and retry with stripQuoted:true, or fetch the messages individually/);
        assert.doesNotMatch(err.message, /^.*Retry with stripQuoted:true to drop/);
        return true;
      },
    );
  });

  it('does not apply the cap when no bodies were requested', async () => {
    // The preview-sized compact response can never approach the cap; the guard must not
    // fire on metadata.
    const { client } = makeClient([makeEmail('e1', 'x'.repeat(120_000))]);
    const messages = parseMessages(await readThread({ threadId: 't1' }, client));
    assert.equal(messages.length, 1);
  });

  it('assertThreadBodiesWithinCap passes a thread exactly at the cap', () => {
    const mode = { stripQuoted: false, raw: false };
    assert.doesNotThrow(() => assertThreadBodiesWithinCap([{ id: 'e1', bytes: THREAD_BODY_BYTE_CAP }], mode));
    assert.throws(() => assertThreadBodiesWithinCap([{ id: 'e1', bytes: THREAD_BODY_BYTE_CAP + 1 }], mode));
  });
});

describe('readThread — field projection', () => {
  it('a default read brings bodyHtmlSize with a projected bodyTextSize, so an HTML-only message is not {} (#250)', async () => {
    // The compact shape: textBody structure with sizes, no values.
    const compact = { id: 'e1', subject: 's', textBody: [{ partId: 'h', type: 'text/html', size: 7000 }] };
    const { client } = makeClient([compact]);
    const messages = parseMessages(await readThread({ threadId: 't1', fields: ['bodyTextSize'] }, client));
    assert.deepEqual(messages, [{ bodyHtmlSize: 7000 }]);
  });

  it('an includeBodies read does not bring bodyHtmlSize with a projected bodyTextSize', async () => {
    const { client } = makeClient([makeHtmlOnlyEmail('e1')]);
    const messages = parseMessages(
      await readThread({ threadId: 't1', includeBodies: true, fields: ['bodyTextSize'] }, client),
    );
    assert.deepEqual(messages, [{}]);
  });

  it('keeps only the projected fields per message', async () => {
    const { client } = makeClient([makeEmail('e1', 'hello'), makeEmail('e2', 'there')]);
    const messages = parseMessages(
      await readThread({ threadId: 't1', fields: ['id', 'subject'] }, client),
    );
    assert.deepEqual(messages, [
      { id: 'e1', subject: 'Message e1' },
      { id: 'e2', subject: 'Message e2' },
    ]);
  });

  it('a projected bodyText keeps its strip signal', async () => {
    const { client } = makeClient([
      makeEmail('e1', 'New words\n\nOn Mon, Jun 15, 2026, Alice wrote:\n> old words'),
    ]);
    const messages = parseMessages(
      await readThread({ threadId: 't1', includeBodies: true, stripQuoted: true, fields: ['bodyText'] }, client),
    );
    assert.equal(messages[0].bodyText, 'New words');
    assert.ok(messages[0].quotedBytesStripped > 0);
  });

  it('a projected bodyText keeps bodyTextFromHtml and bodyHtmlSize on an HTML-only message', async () => {
    const { client } = makeClient([makeHtmlOnlyEmail('e1')]);
    const messages = parseMessages(
      await readThread({ threadId: 't1', includeBodies: true, fields: ['id', 'bodyText'] }, client),
    );
    assert.deepEqual(messages[0], { id: 'e1', bodyText: 'Hello', bodyTextFromHtml: true, bodyHtmlSize: 900 });
  });

  it('rejects fields together with raw', async () => {
    const { client } = makeClient([makeEmail('e1', 'hello')]);
    await assert.rejects(
      () => readThread({ threadId: 't1', raw: true, fields: ['id'] }, client),
      (err: Error) => {
        assert.ok(err instanceof InvalidInputError);
        assert.match(err.message, /fields cannot be combined with raw:true/);
        return true;
      },
    );
  });

  it('the body cap measures the projected output, so projecting bodyText away lifts it', async () => {
    const { client } = makeClient([makeEmail('e1', 'x'.repeat(120_000))]);
    const messages = parseMessages(
      await readThread({ threadId: 't1', includeBodies: true, fields: ['id', 'subject'] }, client),
    );
    assert.deepEqual(messages, [{ id: 'e1', subject: 'Message e1' }]);
  });

  it('an over-cap error still names the largest message when id was not projected', async () => {
    const { client } = makeClient([makeEmail('e1', 'x'.repeat(120_000))]);
    await assert.rejects(
      () => readThread({ threadId: 't1', includeBodies: true, fields: ['bodyText'] }, client),
      (err: Error) => {
        assert.match(err.message, /Largest: e1 \(\d+ bytes\)/);
        return true;
      },
    );
  });
});

describe('readThread — hidden drafts', () => {
  it('keeps the hidden-draft note and returns no draft body', async () => {
    // The client filters drafts out of the fetched set, so a hidden draft's body is
    // dropped with the message: only the count survives.
    const { client } = makeClient([makeEmail('e1', 'visible message')], 1);
    const text = await readThread({ threadId: 't1', includeBodies: true }, client);
    assert.match(text, /Note: 1 draft\(s\) in this thread are hidden/);
    const messages = parseMessages(text);
    assert.equal(messages.length, 1);
    assert.equal(messages[0].bodyText, 'visible message');
  });

  it('omits the note when nothing was hidden', async () => {
    const { client } = makeClient([makeEmail('e1', 'visible message')], 0);
    const text = await readThread({ threadId: 't1', includeBodies: true }, client);
    assert.doesNotMatch(text, /hidden/);
  });

  it('keeps the raw path pure JSON — no note appended', async () => {
    const { client } = makeClient([makeEmail('e1', 'visible message')], 2);
    const text = await readThread({ threadId: 't1', raw: true }, client);
    assert.deepEqual(JSON.parse(text).map((e: any) => e.id), ['e1']);
    assert.doesNotMatch(text, /hidden/);
  });
});

describe('readThread — embedded image parts (#13)', () => {
  // The Apple Mail shape: the image is routed into the body lists and is absent from
  // the JMAP attachments array, so reading that array alone reports nothing.
  const EMBEDDED_IMAGE = {
    partId: 'i-1',
    blobId: 'blob-logo',
    type: 'image/png',
    size: 4096,
    name: 'logo.png',
    cid: 'logo@example.com',
  };

  function makeEmbeddedImageEmail(id: string) {
    return makeEmail(id, 'message with an embedded image', {
      attachments: [],
      textBody: [{ partId: `t-${id}`, type: 'text/plain' }, EMBEDDED_IMAGE],
      htmlBody: [{ partId: `h-${id}`, type: 'text/html' }, EMBEDDED_IMAGE],
    });
  }

  it('lists a body-embedded image on a thread message read with bodies', async () => {
    const { client } = makeClient([makeEmbeddedImageEmail('e1')]);
    const messages = parseMessages(await readThread({ threadId: 't1', includeBodies: true }, client));
    const entries = messages[0].attachments;
    assert.equal(entries.length, 1);
    assert.equal(entries[0].blobId, 'blob-logo');
    assert.equal(entries[0].isInline, true);
    // The Content-ID is carried verbatim so it can be matched to the body's cid: ref.
    assert.equal(entries[0].cid, 'logo@example.com');
  });

  it('lists the same image once, not once per body list it was routed into', async () => {
    const { client } = makeClient([makeEmbeddedImageEmail('e1')]);
    const messages = parseMessages(await readThread({ threadId: 't1', includeBodies: true }, client));
    assert.equal(messages[0].attachments.length, 1);
  });

  it('never lists the text or html body parts themselves as attachments', async () => {
    const { client } = makeClient([makeEmbeddedImageEmail('e1')]);
    const messages = parseMessages(await readThread({ threadId: 't1', includeBodies: true }, client));
    assert.deepEqual(messages[0].attachments.map((a: any) => a.blobId), ['blob-logo']);
  });

  it('leaves the raw thread path as the server sent it', async () => {
    const { client } = makeClient([makeEmbeddedImageEmail('e1')]);
    const emails = JSON.parse(await readThread({ threadId: 't1', raw: true }, client));
    assert.deepEqual(emails[0].attachments, []);
  });
});

describe('get_thread boolean flags', () => {
  it('names the parameter when a boolean flag cannot be read', async () => {
    await assert.rejects(() => readThread({ threadId: 't1', raw: 'yes' }, {} as any), /raw must be true or false/);
    await assert.rejects(() => readThread({ threadId: 't1', includeDrafts: 'yes' }, {} as any), /includeDrafts must be true or false/);
    await assert.rejects(() => readThread({ threadId: 't1', includeBodies: 'yes' }, {} as any), /includeBodies must be true or false/);
    await assert.rejects(() => readThread({ threadId: 't1', stripQuoted: 'yes' }, {} as any), /stripQuoted must be true or false/);
  });
});

describe('readThread memo (#266)', () => {
  const marked = () => makeEmail('e1', 'hello', { blobId: 'B1', messageId: ['m1@example.invalid'], threadId: 't1', keywords: { $hasmemo: true } });
  const memos = () => fakeMemoAccess([{ id: 'N1', forId: 'e1', threadId: 't1', blobId: 'B1', messageId: 'm1@example.invalid', text: 'Call back' }]);

  it('shows the memo, and lists the memo message itself when the thread holds it', async () => {
    const m = memos();
    const memoMessage = makeEmail('N1', 'Call back', { threadId: 't1', keywords: { $memo: true } });
    const { client } = makeClient([marked(), memoMessage], 0, m);
    const [msg, listed] = parseMessages(await readThread({ threadId: 't1' }, client));
    assert.equal(msg.memo, 'Call back');
    assert.equal(listed.id, 'N1', 'the memo message itself is still listed');
    assert.equal(m.calls.length, 3);
  });

  it('looks nothing up under raw, or under fields that name no memo field', async () => {
    for (const args of [{ raw: true }, { fields: ['subject'] }]) {
      const m = memos();
      const { client } = makeClient([marked()], 0, m);
      await readThread({ threadId: 't1', ...args }, client);
      assert.equal(m.calls.length, 0, JSON.stringify(args));
    }
  });
});
