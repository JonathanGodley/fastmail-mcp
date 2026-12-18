// The approval preview, exercised through injected sources: what each tool's prompt shows, and
// that a call is refused when those details are not what this server would show now.

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import {
  PREVIEWED_TOOLS, approvalPreview, assertPreviewMatches, splitPreview,
} from './approval-preview.js';
import type { PreviewSources } from './approval-preview.js';
import type { SchedulingFacts } from './caldav-client.js';
import type { MemoAccess } from './memo.js';

const SAM = { name: 'Sam Lee', email: 'sam@example.com' };
const ALEX = { email: 'alex@example.com' };
const ZERO_WIDTH_SPACE = String.fromCharCode(0x200b);

function draft(overrides: Record<string, any> = {}): any {
  return {
    id: 'd1', subject: 'Friday', from: [{ name: 'Me', email: 'me@example.com' }], to: [SAM, ALEX],
    keywords: { $draft: true },
    textBody: [{ partId: 't', type: 'text/plain' }],
    htmlBody: [{ partId: 'h', type: 'text/html' }],
    bodyValues: {
      t: { value: 'The plain part says something else.' },
      h: { value: '<p>Hi Sam,</p><p>Friday works.</p>' },
    },
    attachments: [],
    ...overrides,
  };
}

const summary = (id: string, n: number) => ({
  id, from: [{ name: `Sender ${n}`, email: `s${n}@example.com` }], subject: `Subject ${n}`,
  receivedAt: '2026-01-15T12:00:00Z',
});

const MAILBOXES = [
  { id: 'mb-a', name: 'Archive', role: 'archive' },
  { id: 'mb-b', name: 'Receipts', parentId: 'mb-a' },
];

interface Stub { email?: any; summaries?: any[]; contact?: any; event?: any; scheduling?: SchedulingFacts; asked?: string[][]; memos?: Array<string | null>; memoTarget?: Record<string, unknown>; memoUsername?: string; noMemosMailbox?: true; memoLookupFails?: true }

/** An account holding message m1 and one memo per text, oldest first; null is a memo whose text cannot be read. */
function memoAccount(
  texts: Array<string | null>, over: Record<string, unknown> = {}, username = 'me@example.com', noMemosMailbox = false, lookupFails = false,
): MemoAccess {
  const target = {
    id: 'm1', threadId: 't1', blobId: 'b1', messageId: ['m1@example.invalid'], subject: 'Lunch',
    from: [SAM], receivedAt: '2026-01-15T12:00:00Z', keywords: { $hasmemo: true }, ...over,
  };
  const memos = texts.map((text, i) => ({
    id: `n${i}`, mailboxIds: { 'mb-memos': true }, keywords: { $memo: true }, inReplyTo: ['m1@example.invalid'],
    'header:X-ME-Memo-For:asText': 'b1', receivedAt: `2026-02-${10 + i}T00:00:00Z`, text,
  }));
  return {
    accountId: 'a',
    username,
    async call(calls) {
      return calls.map(([name, args, tag]) => {
        if (name === 'Mailbox/get') return [name, { list: noMemosMailbox ? [] : [{ id: 'mb-memos', role: 'memos' }] }, tag];
        if (name === 'Thread/get' && lookupFails) return ['error', { type: 'serverFail' }, tag];
        if (name === 'Thread/get') return [name, { list: [{ id: 't1', emailIds: ['m1', ...memos.map(m => m.id)] }] }, tag];
        if (args.fetchTextBodyValues) {
          // A null text is a memo the server answers for with no value for its text part.
          const asked = memos.filter(m => args.ids.includes(m.id));
          return [name, { list: asked.map(m => ({ id: m.id, bodyStructure: { partId: '1', type: 'text/plain' }, textBody: [{ partId: '1' }], bodyValues: m.text === null ? {} : { 1: { value: m.text } } })) }, tag];
        }
        return [name, { list: [target, ...memos].filter(e => args.ids.includes(e.id)) }, tag];
      });
    },
  };
}

// The default event's facts: organised, Sam mailed, ended 2026-01-15T13:00Z.
const ENDED_WITH_SAM: SchedulingFacts = { role: 'organised', mailed: [SAM], silent: [], endMs: Date.UTC(2026, 0, 15, 13), ended: true };
const NO_GUESTS: SchedulingFacts = { role: 'none', mailed: [], silent: [], ended: false };

function sources(stub: Stub = {}): PreviewSources {
  return {
    mail: () => ({
      getEmailById: async () => stub.email ?? draft(),
      getEmailSummaries: async (ids) => {
        stub.asked?.push(ids);
        return stub.summaries ?? ids.map((id, i) => summary(id, i + 1));
      },
      getMailboxes: async () => MAILBOXES,
      memoAccess: async () => memoAccount(stub.memos ?? ['Call Sam'], stub.memoTarget, stub.memoUsername, stub.noMemosMailbox, stub.memoLookupFails),
    }),
    contacts: () => ({
      getContactById: async () => stub.contact
        ?? { id: 'c1', name: { full: 'Sam Lee' }, emails: { e1: { address: 'sam@example.com' } } },
    }),
    calendar: () => ({
      getCalendars: async () => ({
        calendars: [{ id: 'https://cal.example.com/home/', displayName: 'Work' }, { id: 'https://cal.example.com/work/', displayName: 'Home' }],
      }),
      getCalendarEventById: async () => ({
        event: stub.event
          ?? { id: 'e1', url: 'u', title: 'Lunch', start: '2026-01-15T12:00', end: '2026-01-15T13:00', participants: [SAM] },
        scheduling: stub.scheduling ?? (stub.event ? NO_GUESTS : ENDED_WITH_SAM),
      }),
    }),
  };
}

const failing: PreviewSources = {
  mail: () => { throw new Error('offline'); },
  contacts: () => { throw new Error('offline'); },
  calendar: () => { throw new Error('offline'); },
};

async function preview(tool: string, input: object, from: PreviewSources = sources()): Promise<any> {
  const [item] = await approvalPreview({ tool: `mcp__fastmail__${tool}`, input: JSON.stringify(input) }, from);
  assert.equal(item.type, 'text');
  return JSON.parse(item.text).hookSpecificOutput;
}

const CALLS: Record<string, { input: Record<string, unknown>; shows: Record<string, string> }> = {
  send_draft: {
    input: { emailId: 'd1' },
    shows: {
      '1_to': 'Sam Lee <sam@example.com>, alex@example.com', '4_subject': 'Friday',
      '6_from': 'Me <me@example.com>', '8_starts': 'Hi Sam, Friday works.',
    },
  },
  delete_email: {
    input: { emailId: 'm1' },
    shows: { '1_delete': '1 email to Trash', '2_email_1': 'Sender 1, 2026-01-15: Subject 1' },
  },
  bulk_delete: {
    input: { emailIds: ['m1', 'm2'] },
    shows: {
      '1_delete': '2 emails to Trash',
      '2_email_1': 'Sender 1, 2026-01-15: Subject 1', '2_email_2': 'Sender 2, 2026-01-15: Subject 2',
    },
  },
  bulk_move: {
    input: { emailIds: ['m1'], targetMailbox: 'mb-b' },
    shows: { '1_move': '1 email to Archive/Receipts', '2_email_1': 'Sender 1, 2026-01-15: Subject 1' },
  },
  move_email: {
    input: { emailId: 'm1', targetMailbox: 'mb-b' },
    shows: { '1_move': '1 email to Archive/Receipts', '2_email_1': 'Sender 1, 2026-01-15: Subject 1' },
  },
  delete_contact: {
    input: { contactId: 'c1' },
    shows: { '1_delete': 'Sam Lee', '2_emails': 'sam@example.com' },
  },
  update_contact: {
    input: { contactId: 'c1', note: 'x' },
    shows: { '1_change': 'Sam Lee', '2_emails': 'sam@example.com' },
  },
  create_calendar_event: {
    input: { calendarId: 'https://cal.example.com/work/', title: 'Lunch', participants: [{ email: 'sam@example.com', name: 'Sam Lee' }], notify: true },
    shows: { '1_calendar': 'Home', '2_will_email': 'Sam Lee <sam@example.com>' },
  },
  delete_calendar_event: {
    input: { eventId: 'e1' },
    shows: {
      '1_delete': 'Lunch', '2_when': '2026-01-15T12:00 to 2026-01-15T13:00, has ended',
      '3_email': 'no by default: the event has ended', '4_mailed': 'Sam Lee <sam@example.com>',
    },
  },
  update_calendar_event: {
    input: { eventId: 'e1', title: 'Dinner' },
    shows: {
      '1_change': 'Lunch', '2_when': '2026-01-15T12:00 to 2026-01-15T13:00, has ended',
      '3_email': 'no by default: the event has ended', '4_mailed': 'Sam Lee <sam@example.com>',
    },
  },
  respond_to_calendar_event: {
    input: { eventId: 'e1', response: 'Tentative' },
    shows: { '1_answer': 'Lunch', '2_when': '2026-01-15T12:00 to 2026-01-15T13:00', '3_sending': 'tentative' },
  },
  set_email_memo: {
    input: { emailId: 'm1', text: 'Book a table' },
    shows: { '1_memo_on': 'Sam Lee, 2026-01-15: Lunch', '2_removes_1': 'Call Sam', '4_new_memo': 'Book a table' },
  },
  delete_mailbox: {
    input: { mailbox: 'mb-b' },
    shows: { '1_delete': 'Archive/Receipts' },
  },
};

describe('approval_preview', () => {
  it('has a case below for every previewed tool', () => {
    assert.deepEqual(Object.keys(CALLS).sort(), [...PREVIEWED_TOOLS].sort());
  });

  for (const [tool, { input, shows }] of Object.entries(CALLS)) {
    it(`${tool}: adds the details ahead of the input and asks`, async () => {
      const out = await preview(tool, input);
      assert.equal(out.hookEventName, 'PreToolUse');
      assert.equal(out.permissionDecision, 'ask');
      assert.equal(out.permissionDecisionReason, 'Check the details above before approving.');
      assert.deepEqual(out.updatedInput, { ...shows, ...input });
      assert.deepEqual(Object.keys(out.updatedInput), [...Object.keys(shows), ...Object.keys(input)]);
    });

    it(`${tool}: the tool accepts its own preview and refuses a changed, missing or added field`, async () => {
      const split = splitPreview(tool, (await preview(tool, input)).updatedInput);
      assert.deepEqual(split.args, input);
      await assertPreviewMatches(tool, split.args, split.preview!, sources());

      const [first, ...rest] = Object.keys(shows);
      const refused = { message: /^Nothing was done: the details shown for approval do not match.*Call the tool again with its own parameters only/ };
      await assert.rejects(assertPreviewMatches(tool, input, { ...shows, [first]: 'someone else' }, sources()), refused);
      await assert.rejects(assertPreviewMatches(tool, input, { ...shows, '9_note': 'all fine' }, sources()), refused);
      const without = Object.fromEntries(rest.map(k => [k, shows[k]]));
      await assert.rejects(assertPreviewMatches(tool, input, without, sources()), refused);
    });

    it(`${tool}: says so when the lookup fails, and the tool accepts only that exact text`, async () => {
      const out = await preview(tool, input, failing);
      assert.equal(out.permissionDecision, 'ask');
      assert.deepEqual(out.updatedInput, {
        '1_lookup_failed': 'Could not look this up, so nothing here says what it affects.', ...input,
      });
      const { preview: marker } = splitPreview(tool, out.updatedInput);
      await assertPreviewMatches(tool, input, marker!, failing);
      await assert.rejects(assertPreviewMatches(tool, input, { '1_lookup_failed': 'Safe to approve.' }, sources()), /Nothing was done/);
      await assert.rejects(assertPreviewMatches(tool, input, { ...marker, '2_note': 'Safe.' }, sources()), /Nothing was done/);
    });
  }

  it('drops preview fields the caller wrote itself', async () => {
    const out = await preview('send_draft', { emailId: 'd1', '1_to': 'forged@example.com', '9_note': 'ok' });
    assert.equal(out.updatedInput['1_to'], CALLS.send_draft.shows['1_to']);
    assert.ok(!('9_note' in out.updatedInput));
  });

  it('finds the tool under a server name that itself holds a double underscore', async () => {
    const [item] = await approvalPreview({ tool: 'mcp__my__fastmail__delete_contact', input: '{"contactId":"c1"}' }, sources());
    assert.equal(JSON.parse(item.text).hookSpecificOutput.updatedInput['1_delete'], 'Sam Lee');
  });

  it('rejects a tool it does not cover', async () => {
    await assert.rejects(preview('get_email', { emailId: 'd1' }), /does not cover this tool/);
    await assert.rejects(preview('constructor', {}), /does not cover this tool/);
  });
});

describe('send_draft details', () => {
  it('shows cc, bcc, reply-to and attachments when present', async () => {
    const email = draft({
      cc: [ALEX], bcc: [{ email: 'b@example.com' }], replyTo: [{ email: 'r@example.com' }],
      attachments: [{ blobId: 'b1', partId: '3', type: 'application/pdf', name: 'plan.pdf' }, { blobId: 'b2', partId: '4', type: 'image/png' }],
    });
    const shown = (await preview('send_draft', { emailId: 'd1' }, sources({ email }))).updatedInput;
    assert.equal(shown['2_cc'], 'alex@example.com');
    assert.equal(shown['3_bcc'], 'b@example.com');
    assert.equal(shown['5_attachments'], 'plan.pdf, unnamed image/png');
    assert.equal(shown['7_reply_to'], 'r@example.com');
  });

  it('names an attachment whose stored name is absent or shows as nothing', async () => {
    const attachments = [ZERO_WIDTH_SPACE, undefined, 'a.pdf']
      .map((name, i) => ({ blobId: `b${i}`, partId: `a${i}`, type: 'application/pdf', name }));
    const email = draft({ attachments });
    const out = (await preview('send_draft', { emailId: 'd1' }, sources({ email }))).updatedInput;
    assert.equal(out['5_attachments'], 'unnamed application/pdf, unnamed application/pdf, a.pdf');
  });

  it('marks an address that holds characters the prompt cannot show', async () => {
    const email = draft({ to: [{ name: 'Sam', email: `sam${ZERO_WIDTH_SPACE}@example.com` }] });
    const out = (await preview('send_draft', { emailId: 'd1' }, sources({ email }))).updatedInput;
    assert.equal(out['1_to'], 'Sam <sam@example.com (not exactly as stored)>');
  });

  it('reads every text part of the body in order', async () => {
    const email = draft({
      htmlBody: [{ partId: 'p', type: 'text/plain' }, { partId: 'i', type: 'image/png' }, { partId: 'q', type: 'text/html' }],
      bodyValues: { p: { value: 'I resign\neffective <b>today</b>.' }, q: { value: '<p>Sent from my phone</p>' } },
    });
    const out = (await preview('send_draft', { emailId: 'd1' }, sources({ email }))).updatedInput;
    assert.equal(out['8_starts'], 'I resign effective <b>today</b>. Sent from my phone');
  });

  it('says so when the body has no text to show', async () => {
    const remote = draft({ bodyValues: { t: { value: 'Other text' }, h: { value: '<img src="https://x.example/a.png">' } } });
    for (const email of [remote, draft({ textBody: undefined, htmlBody: undefined, bodyValues: undefined, attachments: undefined })]) {
      const out = (await preview('send_draft', { emailId: 'd1' }, sources({ email }))).updatedInput;
      assert.equal(out['8_starts'], '(no readable text)');
    }
  });

  it('reads the plain text of a text-only draft', async () => {
    const textOnly = draft({ htmlBody: [{ partId: 't', type: 'text/plain' }] });
    assert.equal((await preview('send_draft', { emailId: 'd1' }, sources({ email: textOnly }))).updatedInput['8_starts'], 'The plain part says something else.');
  });

  it('shows a placeholder for a body that is only an embedded image', async () => {
    const email = draft({ bodyValues: { h: { value: '<img src="cid:logo">' } } });
    assert.equal((await preview('send_draft', { emailId: 'd1' }, sources({ email }))).updatedInput['8_starts'], '[image]');
  });

  it('caps the opening, keeps a long address whole and counts recipients left out', async () => {
    const long = `${'a'.repeat(100)}@example.com`;
    const email = draft({
      to: [{ name: 'N'.repeat(60), email: long }, ...Array.from({ length: 24 }, (_, i) => ({ email: `p${i}@example.com` }))],
      bodyValues: { t: { value: '' }, h: { value: `<p>${'x'.repeat(400)}</p>` } },
    });
    const shown = (await preview('send_draft', { emailId: 'd1' }, sources({ email }))).updatedInput;
    assert.ok(shown['1_to'].startsWith(`${'N'.repeat(40)}… <${long}>, p0@example.com`));
    assert.ok(shown['1_to'].endsWith('p18@example.com, …and 5 more'));
    assert.equal(shown['8_starts'], `${'x'.repeat(300)}…`);
  });

  it('keeps text written by others from forging a line or a field', async () => {
    const email = draft({ subject: 'Hi"\n1_to: "safe@example.com' });
    const shown = (await preview('send_draft', { emailId: 'd1' }, sources({ email }))).updatedInput;
    assert.equal(shown['4_subject'], "Hi'1_to: 'safe@example.com");
  });
});

describe('bulk and event details', () => {
  it('lists the first five emails, counts the rest, and collapses duplicates', async () => {
    const asked: string[][] = [];
    const ids = ['a', 'a', 'b', 'c', 'd', 'e', 'f', 'g'];
    const shown = (await preview('bulk_delete', { emailIds: ids }, sources({ asked }))).updatedInput;
    assert.deepEqual(asked, [['a', 'b', 'c', 'd', 'e']]);
    assert.equal(shown['1_delete'], '7 emails to Trash');
    assert.equal(shown['3_not_shown'], '2 more');
    assert.ok('2_email_5' in shown && !('2_email_6' in shown));
  });

  it('reads the lenient string form of emailIds and marks an id that is not there', async () => {
    const shown = (await preview('bulk_delete', { emailIds: 'a,b' }, sources({ summaries: [summary('b', 2)] }))).updatedInput;
    assert.equal(shown['1_delete'], '2 emails to Trash');
    assert.equal(shown['2_email_1'], 'not found');
    assert.equal(shown['2_email_2'], 'Sender 2, 2026-01-15: Subject 2');
  });

  it('says there are no emails when the list is missing', async () => {
    assert.deepEqual((await preview('bulk_delete', {})).updatedInput, { '1_delete': '0 emails to Trash' });
    assert.deepEqual((await preview('bulk_move', { targetMailbox: 'mb-a' })).updatedInput, { '1_move': '0 emails to Archive', targetMailbox: 'mb-a' });
  });

  it('names a sender by address, or says unknown, and copes with no date', async () => {
    const summaries = [{ id: 'a', from: [{ email: 'x@example.com' }], subject: 'S' }, { id: 'b' }];
    const shown = (await preview('bulk_delete', { emailIds: ['a', 'b'] }, sources({ summaries }))).updatedInput;
    assert.equal(shown['2_email_1'], 'x@example.com: S');
    assert.equal(shown['2_email_2'], 'unknown sender: (no subject)');
  });

  it('shows the occurrence, not the series start, when one occurrence is deleted', async () => {
    const shown = (await preview('delete_calendar_event', { eventId: 'e1', occurrence: '2026-02-05T12:00' })).updatedInput;
    assert.equal(shown['1_delete'], 'one occurrence of Lunch');
    assert.equal(shown['2_when'], '2026-02-05T12:00');
  });

  it('shows the organizer of an event, with or without attendees', async () => {
    const event = { id: 'e1', url: 'u', title: 'Review', organizer: { email: 'boss@example.com' } };
    const scheduling: SchedulingFacts = { role: 'received', mailed: [], silent: [], ended: false };
    const alone = (await preview('delete_calendar_event', { eventId: 'e1' }, sources({ event, scheduling }))).updatedInput;
    assert.deepEqual(alone, {
      '1_delete': 'Review', '2_when': 'end unreadable, so counted as not ended',
      '3_email': 'yes by default: a received invitation that has not ended',
      '6_organizer': 'boss@example.com (not you: an invitation you received)', eventId: 'e1',
    });
  });

  it('states the default and the inputs it turned on', async () => {
    const event = { id: 'e1', url: 'u', title: 'Sync', start: '2027-01-10T09:00', end: '2027-01-10T10:00', organizer: { email: 'me@example.com' } };
    const facts = (over: Partial<SchedulingFacts>): SchedulingFacts =>
      ({ role: 'organised', mailed: [SAM], silent: [ALEX], endMs: Date.UTC(2027, 0, 10), ended: false, ...over });
    const show = async (tool: string, input: object, over: Partial<SchedulingFacts> = {}) =>
      (await preview(tool, { eventId: 'e1', ...input }, sources({ event, scheduling: facts(over) }))).updatedInput;

    const on = await show('delete_calendar_event', {});
    assert.equal(on['2_when'], '2027-01-10T09:00 to 2027-01-10T10:00, has not ended');
    assert.equal(on['3_email'], 'yes by default: a guest is one the server mails and the event has not ended');
    assert.equal(on['4_mailed'], 'Sam Lee <sam@example.com>');
    assert.equal(on['5_silent'], 'alex@example.com');
    assert.equal(on['6_organizer'], 'me@example.com (you)');
    assert.equal((await show('delete_calendar_event', {}, { mailed: [] }))['3_email'], 'no by default: no guest is one the server mails');
    // An explicit value decides it, so the end is not shown as an input.
    const off = await show('delete_calendar_event', { notify: 'false' });
    assert.equal(off['3_email'], 'no: notify is false');
    assert.equal(off['2_when'], '2027-01-10T09:00 to 2027-01-10T10:00');
    assert.equal((await show('update_calendar_event', { title: 'x', notify: true }))['3_email'], 'yes: notify is true');
    // A move is judged on the new end at the write.
    assert.equal((await show('update_calendar_event', { end: '2027-02-01T10:00:00' }, { ended: true }))['3_email'], 'yes by default, unless the new end has passed');
    assert.equal((await show('update_calendar_event', { start: '2027-02-01T09:00:00' }, { mailed: [] }))['3_email'], 'no by default: no guest is one the server mails');
    // Guests added to an event with none are written silent by default.
    const adding = await show('update_calendar_event', { participants: ['c@example.com'] }, { role: 'none', mailed: [], silent: [] });
    assert.equal(adding['3_email'], 'no by default: no guest is one the server mails');
    // notify: true on an update invites the silent guests, and says so.
    assert.equal((await show('update_calendar_event', { notify: true }))['5_silent'], 'alex@example.com (this call invites them)');
    assert.equal((await show('delete_calendar_event', { notify: true }))['5_silent'], 'alex@example.com');
    // A received invitation mails only its organizer, so its attendee lists are not shown.
    const received = await show('delete_calendar_event', {}, { role: 'received' });
    assert.ok(!('4_mailed' in received) && !('5_silent' in received));
    // One occurrence's delete never mails, so it states no default.
    assert.ok(!('3_email' in (await show('delete_calendar_event', { occurrence: '2027-01-11T09:00' }))));
  });

  it('says what an update\'s participants do to each guest (F8)', async () => {
    const event = { id: 'e1', url: 'u', title: 'Sync', organizer: { email: 'me@example.com' } };
    const carol = { email: 'carol@example.com' };
    const scheduling: SchedulingFacts = { role: 'organised', mailed: [SAM, carol], silent: [ALEX], ended: false };
    const show = async (input: object) =>
      (await preview('update_calendar_event', { eventId: 'e1', ...input }, sources({ event, scheduling }))).updatedInput;
    // Keeps Sam, drops Carol and Alex, adds Dee; Sam is mailed, so notify is on by default.
    const participants = ['sam@example.com', 'dee@example.com', 'me@example.com'];
    const on = await show({ participants });
    assert.equal(on['4_added'], 'dee@example.com (invited)');
    assert.equal(on['4_kept'], 'sam@example.com (told of the change)');
    assert.equal(on['4_removed'], 'carol@example.com (cancelled), alex@example.com (not told)');
    assert.ok(!('4_mailed' in on) && !('5_silent' in on));
    const off = await show({ participants, notify: false });
    assert.equal(off['4_added'], 'dee@example.com (written silent)');
    assert.equal(off['4_removed'], 'carol@example.com (not told), alex@example.com (not told)');
    // An explicit true invites a kept silent guest; a move leaves the outcome to the new end.
    assert.equal((await show({ participants: ['alex@example.com'], notify: true }))['4_kept'], 'alex@example.com (invited)');
    assert.equal((await show({ participants: ['alex@example.com'] }))['4_kept'], 'alex@example.com (stays silent)');
    assert.equal((await show({ participants: ['dee@example.com'], end: '2027-02-01T10:00:00' }))['4_added'],
      'dee@example.com (invited if notify is on, else written silent)');
  });

  it('says it cannot tell when the address set could not be read, and shows an end judged without an instant', async () => {
    const event = { id: 'e1', url: 'u', title: 'Sync', organizer: { email: 'boss@example.com' } };
    const unknown = (await preview('delete_calendar_event', { eventId: 'e1' },
      sources({ event, scheduling: { role: 'unknown', mailed: [], silent: [], ended: false } }))).updatedInput;
    assert.equal(unknown['3_email'], 'cannot tell: this account\'s calendar addresses could not be read');
    assert.equal(unknown['6_organizer'], 'boss@example.com (cannot tell whether this is you)');
    const ended = (await preview('delete_calendar_event', { eventId: 'e1' },
      sources({ event, scheduling: { role: 'received', mailed: [], silent: [], ended: true } }))).updatedInput;
    assert.equal(ended['2_when'], 'has ended');
    const silentOrganizer = (await preview('delete_calendar_event', { eventId: 'e1' },
      sources({ event, scheduling: { role: 'received', mailed: [], silent: [], ended: false, organizerSilent: true } }))).updatedInput;
    assert.equal(silentOrganizer['3_email'], 'no by default: the organizer line leaves this event\'s mail to another client');
  });

  it('refuses a call whose event has ended since the prompt', async () => {
    const event = { id: 'e1', url: 'u', title: 'Sync', start: '2027-01-10T09:00', end: '2027-01-10T10:00' };
    const before: SchedulingFacts = { role: 'organised', mailed: [SAM], silent: [], endMs: 1, ended: false };
    const split = splitPreview('delete_calendar_event', (await preview('delete_calendar_event', { eventId: 'e1' }, sources({ event, scheduling: before }))).updatedInput);
    await assert.rejects(
      assertPreviewMatches('delete_calendar_event', split.args, split.preview!, sources({ event, scheduling: { ...before, ended: true } })),
      /Nothing was done/,
    );
  });

  it('says a new event\'s guests will not be emailed unless notify is true', async () => {
    const input = { calendarId: 'Work', title: 'x', participants: [{ email: 'sam@example.com' }] };
    const quiet = (await preview('create_calendar_event', input)).updatedInput;
    assert.equal(quiet['2_will_not_email'], 'sam@example.com');
    assert.ok(!('2_will_email' in quiet));
    assert.equal((await preview('create_calendar_event', { ...input, notify: 'false' })).updatedInput['2_will_not_email'], 'sam@example.com');
  });

  it('leaves the answer out of the prompt when the call carries none', async () => {
    const shown = (await preview('respond_to_calendar_event', { eventId: 'e1' })).updatedInput;
    assert.equal('3_sending' in shown, false);
  });

  it('lists only the organizer as who an answer emails, never the other attendees', async () => {
    const event = { id: 'e1', url: 'u', title: 'Review', participants: [SAM, ALEX], organizer: { name: 'Boss', email: 'boss@example.com' } };
    const shown = (await preview('respond_to_calendar_event', { eventId: 'e1', response: 'declined' }, sources({ event }))).updatedInput;
    assert.deepEqual(shown, {
      '1_answer': 'Review', '3_sending': 'declined', '4_would_email': 'Boss <boss@example.com>', eventId: 'e1', response: 'declined',
    });
  });

  it('lists the five newest memos a memo call would remove, counts the rest, and cuts each at 300 characters', async () => {
    const long = 'x'.repeat(301);
    const texts = ['first', 'second', 'third', 'fourth', 'fifth', long];
    const shown = (await preview('set_email_memo', { emailId: 'm1', text: '  ' }, sources({ memos: texts }))).updatedInput;
    assert.equal(shown['2_removes_1'], `${'x'.repeat(300)}…`);
    assert.equal(shown['2_removes_2'], 'fifth');
    assert.equal(shown['2_removes_5'], 'second');
    assert.equal(shown['2_removes_6'], undefined);
    assert.equal(shown['3_not_shown'], '1 more');
    assert.equal(shown['4_new_memo'], 'clear the memo');
  });

  it('shows why a memo call would be refused, instead of the memos it would remove', async () => {
    const shown = (await preview('set_email_memo', { emailId: 'm1', text: 'x' }, sources({ memoTarget: { keywords: { $draft: true } } }))).updatedInput;
    assert.match(shown['2_refused'], /draft/);
    assert.equal(Object.keys(shown).some(k => k.startsWith('2_removes')), false);
  });

  it('shows every refusal the call itself would raise', async () => {
    const cases: Array<[Record<string, unknown>, Stub, RegExp]> = [
      [{ emailId: 'm1', text: 'note' }, { noMemosMailbox: true }, /no Memos mailbox/],
      [{ emailId: 'm1', text: String.fromCharCode(0x200b) }, {}, /no visible text/],
      [{ emailId: 'm1', text: 'note' }, { memoUsername: 'Me <me@example.com>' }, /username/],
    ];
    for (const [input, stub, pattern] of cases) {
      const shown = (await preview('set_email_memo', input, sources(stub))).updatedInput;
      assert.match(shown['2_refused'] ?? '', pattern, JSON.stringify(stub));
      assert.equal(Object.keys(shown).some(k => k.startsWith('2_removes')), false);
    }
  });

  it('reads a memo call with no text as a clear, trims its id, and shows a memo with no visible text as such', async () => {
    const shown = (await preview('set_email_memo', { emailId: ' m1 ' }, sources({ memos: [String.fromCharCode(0x200b)] }))).updatedInput;
    assert.equal(shown['1_memo_on'], 'Sam Lee, 2026-01-15: Lunch');
    assert.equal(shown['2_removes_1'], '(no text)');
    assert.equal(shown['4_new_memo'], 'clear the memo');
  });

  it('counts no memo beyond the fifth when there are exactly five', async () => {
    const shown = (await preview('set_email_memo', { emailId: 'm1', text: '' }, sources({ memos: ['a', 'b', 'c', 'd', 'e'] }))).updatedInput;
    assert.equal(shown['2_removes_5'], 'a');
    assert.equal('3_not_shown' in shown, false);
  });

  it('says the lookup failed, rather than showing a refusal, when the memo lookup fails', async () => {
    const shown = (await preview('set_email_memo', { emailId: 'm1', text: 'x' }, sources({ memoLookupFails: true }))).updatedInput;
    assert.deepEqual(Object.keys(shown).filter(k => /^\d_/.test(k)), ['1_lookup_failed']);
  });

  it('says a memo call removes no memo when there is none', async () => {
    const shown = (await preview('set_email_memo', { emailId: 'm1', text: 'Hi\nthere' }, sources({ memos: [] }))).updatedInput;
    assert.deepEqual(shown, { '1_memo_on': 'Sam Lee, 2026-01-15: Lunch', '2_removes': 'no memo', '4_new_memo': 'Hi there', emailId: 'm1', text: 'Hi\nthere' });
  });

  it('names a time zone it could not read', async () => {
    const whenOf = async (zones: object) => {
      const event = { id: 'e1', url: 'u', title: 'Call', start: '2026-01-15T12:00', end: '2026-01-15T13:00', ...zones };
      return (await preview('update_calendar_event', { eventId: 'e1' }, sources({ event }))).updatedInput['2_when'];
    };
    assert.equal(await whenOf({ unresolvedTimeZone: 'Mars/Base' }), '2026-01-15T12:00 (Mars/Base time) to 2026-01-15T13:00');
    assert.equal(await whenOf({ unresolvedEndTimeZone: 'Moon' }), '2026-01-15T12:00 to 2026-01-15T13:00 (Moon time)');
    assert.equal(await whenOf({ unresolvedTimeZone: 'Mars/Base', unresolvedEndTimeZone: 'Moon' }), '2026-01-15T12:00 (Mars/Base time) to 2026-01-15T13:00 (Moon time)');
  });

  it('finds a new event\'s calendar by name or url, and says when there is none', async () => {
    const calendarOf = async (calendarId: string) =>
      (await preview('create_calendar_event', { calendarId, title: 'x' })).updatedInput;
    assert.equal((await calendarOf(' Work '))['1_calendar'], 'Work');
    const missing = await calendarOf('Nope');
    assert.equal(missing['1_calendar'], 'not found');
    assert.ok(!('2_will_email' in missing));
  });

  it('looks a contact up by its trimmed id, as the tool does', async () => {
    const asked: string[] = [];
    const from = sources();
    from.contacts = () => ({ getContactById: async (id) => { asked.push(id); return { id }; } });
    await preview('delete_contact', { contactId: ' c1 ' }, from);
    assert.deepEqual(asked, ['c1']);
  });

  it('names an organisation that has no person\'s name, and a mailbox that has none', async () => {
    const contact = { id: 'c1', organizations: { o1: { name: 'Acme' } } };
    assert.equal((await preview('delete_contact', { contactId: 'c1' }, sources({ contact }))).updatedInput['1_delete'], 'Acme');
    const from = sources();
    const mail = from.mail();
    from.mail = () => ({ ...mail, getMailboxes: async () => [{ id: 'mb-x', name: '' }] });
    assert.equal((await preview('delete_mailbox', { mailbox: 'mb-x' }, from)).updatedInput['1_delete'], 'a mailbox with no name (mb-x)');
  });

  it('treats a blank name as no name', async () => {
    const contact = { id: 'c1', name: { full: ' ' }, emails: { e1: { address: 'sam@example.com' } } };
    const deleted = (await preview('delete_contact', { contactId: 'c1' }, sources({ contact }))).updatedInput;
    assert.equal(deleted['1_delete'], 'a contact with no name');
    const email = draft({ to: [{ name: ' ', email: 'sam@example.com' }] });
    assert.equal((await preview('send_draft', { emailId: 'd1' }, sources({ email }))).updatedInput['1_to'], 'sam@example.com');
    const summaries = [{ id: 'a', from: [{ name: ' ', email: 'x@example.com' }], subject: 'S' }];
    assert.equal((await preview('delete_email', { emailId: 'a' }, sources({ summaries }))).updatedInput['2_email_1'], 'x@example.com: S');
  });

  it('says so when a subject or a title is blank', async () => {
    const summaries = [{ id: 'a', from: [{ email: 'x@example.com' }], subject: `${ZERO_WIDTH_SPACE} ` }];
    assert.equal((await preview('delete_email', { emailId: 'a' }, sources({ summaries }))).updatedInput['2_email_1'], 'x@example.com: (no subject)');
    const email = draft({ subject: `${ZERO_WIDTH_SPACE} ` });
    assert.equal((await preview('send_draft', { emailId: 'd1' }, sources({ email }))).updatedInput['4_subject'], '(no subject)');
    const event = { id: 'e1', url: 'u', title: `${ZERO_WIDTH_SPACE} ` };
    assert.equal((await preview('delete_calendar_event', { eventId: 'e1' }, sources({ event }))).updatedInput['1_delete'], 'an event with no title');
  });

  it('copes with an event and a contact that carry almost nothing', async () => {
    const event = { id: 'e1', url: 'u', title: 'Note' };
    assert.deepEqual((await preview('delete_calendar_event', { eventId: 'e1' }, sources({ event }))).updatedInput, { '1_delete': 'Note', eventId: 'e1' });
    const contact = { id: 'c1' };
    assert.deepEqual((await preview('delete_contact', { contactId: 'c1' }, sources({ contact }))).updatedInput, { '1_delete': 'a contact with no name', contactId: 'c1' });
  });
});

describe('splitPreview', () => {
  it('leaves a call without preview fields, and every uncovered tool, untouched', () => {
    const args = { emailId: 'd1' };
    assert.deepEqual(splitPreview('send_draft', args), { args });
    const numbered = { '1_to': 'x' };
    assert.deepEqual(splitPreview('get_email', numbered), { args: numbered });
    assert.deepEqual(splitPreview('toString', numbered), { args: numbered });
  });

  it('takes only numbered names, so a misspelled parameter still reaches the strict check', () => {
    const { args } = splitPreview('send_draft', { '1_to': 'x', emailid: 'd1', a_1_to: 'y', '12_to': 'z', '1_to!': 'w' });
    assert.deepEqual(args, { emailid: 'd1', a_1_to: 'y', '12_to': 'z', '1_to!': 'w' });
  });
});
