// Readable details for a tool call a person approves (#265). A client hook calls the unlisted
// `approval_preview` tool, which adds numbered fields to the call's input; the tool itself
// then refuses fields that no longer match. The contract is in docs/conventions.md.

import { coerceParticipants, coerceStringArray, describeUntrustedAt, InvalidInputError, joinCapped, toolJson } from './coerce.js';
import { htmlToText } from './body-format.js';
import { simplifyEmail } from './email-formatter.js';
import { simplifyContact } from './response-formatters.js';
import { buildMailboxPathMap, resolveMailbox } from './jmap-client.js';
import type { CalendarEvent } from './caldav-client.js';
import { memoCallState } from './memo.js';
import type { MemoAccess } from './memo.js';

export const APPROVAL_PREVIEW_TOOL = 'approval_preview';

export type PreviewFields = Record<string, string>;

/** Getters, so a call needs only the credentials of the service it looks in. */
export interface PreviewSources {
  mail(): {
    getEmailById(id: string): Promise<any>;
    getEmailSummaries(ids: string[]): Promise<any[]>;
    getMailboxes(): Promise<any[]>;
    memoAccess(): Promise<MemoAccess>;
  };
  contacts(): { getContactById(id: string): Promise<any> };
  calendar(): {
    getCalendarEventById(id: string): Promise<{ event: CalendarEvent }>;
    getCalendars(): Promise<{ calendars: Array<{ id: string; displayName: string }> }>;
  };
}

// A phone shows about seven lines of a call's input before it scrolls.
const LISTED_EMAILS = 5;
const LISTED_ATTACHMENTS = 5;
// Wide enough for any ordinary recipient list; a longer one states how many it left out.
const LISTED_PEOPLE = 20;
const NAME_MAX = 40;
const TEXT_MAX = 80;
// The longest address SMTP carries (RFC 5321 section 4.5.3.1.3): an address is never cut.
const ADDRESS_MAX = 254;
const MAILBOX_PATH_MAX = 200;
// A greeting and a sentence or two.
const OPENING_MAX = 300;

// No declared parameter starts with a digit, so these names cannot collide with one. The
// number fixes the order, because some clients sort a call's input by name.
const PREVIEW_KEY = /^\d_[a-z0-9_]+$/;

const LOOKUP_FAILED_KEY = '1_lookup_failed';
// Constant, and accepted only verbatim: this is the one field the server does not look up again.
const LOOKUP_FAILED = 'Could not look this up, so nothing here says what it affects.';

/** Stored text as shown, '' when it is absent or blank. */
const shown = (value: unknown, max = NAME_MAX): string => describeUntrustedAt(value, max).trim();

function person(p: { name?: string; email?: string }): string {
  const stored = String(p.email ?? '');
  const address = describeUntrustedAt(stored, ADDRESS_MAX);
  // The mail goes to the stored address, so one the clean-up changed must not read as the clean one.
  const marked = address === stored ? address : `${address} (not exactly as stored)`;
  const name = shown(p.name);
  return name ? `${name} <${marked}>` : marked;
}

const people = (list: any[] | undefined): string | undefined =>
  list?.length ? joinCapped(list.map(person), ', ', LISTED_PEOPLE) : undefined;

/**
 * The opening of what an html-reading recipient is sent: every text part of `htmlBody`, in
 * order. It includes text the html hides, such as a preheader, so it can differ from what they see.
 */
function opening(raw: any): string {
  const text = (raw.htmlBody ?? []).map((part: any) => {
    const value = raw.bodyValues?.[part.partId]?.value ?? '';
    return part.type === 'text/html' ? htmlToText(value, 'unconditional') : value;
  }).join(' ');
  // Line breaks become spaces because the clean-up drops them, joining two words.
  return shown(text.replace(/\s/g, ' '), OPENING_MAX) || '(no readable text)';
}

async function sendFields(args: any, sources: PreviewSources): Promise<Record<string, string | undefined>> {
  const raw = await sources.mail().getEmailById(args.emailId);
  const email = simplifyEmail(raw) as Record<string, any>;
  const files = (email.attachments ?? []).map((a: any) => shown(a.name, TEXT_MAX) || `unnamed ${shown(a.contentType)}`);
  return {
    '1_to': people(raw.to),
    '2_cc': people(raw.cc),
    '3_bcc': people(raw.bcc),
    '4_subject': shown(email.subject, TEXT_MAX) || '(no subject)',
    '5_attachments': files.length ? joinCapped(files, ', ', LISTED_ATTACHMENTS) : undefined,
    '6_from': people(raw.from),
    '7_reply_to': people(raw.replyTo),
    '8_starts': opening(raw),
  };
}

function emailLine(raw: any): string {
  const { subject, date } = simplifyEmail(raw);
  const sender = raw.from?.[0];
  // No double quotes: a client prints the input as JSON, so they would read as \". The subject
  // goes last so that nothing it says can pass for the sender or the date.
  return `${shown(sender?.name) || shown(sender?.email, ADDRESS_MAX) || 'unknown sender'}` +
    `${date ? `, ${date.slice(0, 10)}` : ''}: ${shown(subject, TEXT_MAX) || '(no subject)'}`;
}

async function emailFields(
  verb: string, destination: string, ids: string[], sources: PreviewSources,
): Promise<PreviewFields> {
  const unique = [...new Set(ids)];
  const listed = unique.slice(0, LISTED_EMAILS);
  const byId = new Map((await sources.mail().getEmailSummaries(listed)).map(e => [e.id, e]));
  const fields: PreviewFields = {
    [`1_${verb}`]: `${unique.length} ${unique.length === 1 ? 'email' : 'emails'} to ${destination}`,
  };
  listed.forEach((id, i) => {
    const raw = byId.get(id);
    fields[`2_email_${i + 1}`] = raw ? emailLine(raw) : 'not found';
  });
  if (unique.length > listed.length) fields['3_not_shown'] = `${unique.length - listed.length} more`;
  return fields;
}

const eventTitle = (event: CalendarEvent) => shown(event.title, TEXT_MAX) || 'an event with no title';

function eventWhen(event: CalendarEvent): string {
  const clock = (time: string | undefined, unresolvedZone: string | undefined) =>
    time && shown(time) + (unresolvedZone ? ` (${shown(unresolvedZone)} time)` : '');
  const { start, end, unresolvedTimeZone, unresolvedEndTimeZone } = event;
  // The event does not say whether an unlabelled end shares the start's unresolved zone.
  return [clock(start, unresolvedTimeZone), clock(end, unresolvedEndTimeZone)].filter(Boolean).join(' to ');
}

async function eventFields(
  verb: string, args: any, sources: PreviewSources,
): Promise<Record<string, string | undefined>> {
  const { event } = await sources.calendar().getCalendarEventById(args.eventId);
  const one = args.occurrence != null;
  return {
    [`1_${verb}`]: `${one ? 'one occurrence of ' : ''}${eventTitle(event)}`,
    '2_when': one ? shown(args.occurrence) : eventWhen(event),
    '3_may_email': people(event.participants),
    // Removing yourself from someone else's event can send them a reply.
    '4_organizer': event.organizer && person(event.organizer),
  };
}

/** An answer mails the organizer alone, and only if it is written: a refusal or a no-op mails nobody. */
async function respondFields(args: any, sources: PreviewSources): Promise<Record<string, string | undefined>> {
  const { event } = await sources.calendar().getCalendarEventById(args.eventId);
  return {
    '1_answer': eventTitle(event),
    '2_when': eventWhen(event),
    '3_sending': shown(String(args.response ?? '').toLowerCase()),
    '4_would_email': event.organizer && person(event.organizer),
  };
}

/** Every memo the call would remove, as set_email_memo's own lookup finds them, or why it would refuse. */
async function memoFields(args: any, sources: PreviewSources): Promise<PreviewFields> {
  const text = typeof args.text === 'string' ? args.text : '';
  const state = await memoCallState(await sources.mail().memoAccess(), String(args.emailId).trim(), text);
  const memoText = (value: string) => shown(value.replace(/\s/g, ' '), OPENING_MAX) || '(no text)';
  const fields: PreviewFields = { '1_memo_on': emailLine(state.target) };
  if (state.refusal !== undefined) {
    fields['2_refused'] = shown(state.refusal, OPENING_MAX);
    return fields;
  }
  const { memos } = state;
  if (memos.length === 0) fields['2_removes'] = 'no memo';
  memos.slice(0, LISTED_EMAILS).forEach((m, i) => {
    fields[`2_removes_${i + 1}`] = memoText(m.text);
  });
  if (memos.length > LISTED_EMAILS) fields['3_not_shown'] = `${memos.length - LISTED_EMAILS} more`;
  fields['4_new_memo'] = text.trim() === '' ? 'clear the memo' : memoText(text);
  return fields;
}

async function newEventFields(args: any, sources: PreviewSources): Promise<Record<string, string | undefined>> {
  const { calendars } = await sources.calendar().getCalendars();
  const wanted = String(args.calendarId).trim();
  const calendar = calendars.find(c => c.id === wanted) ?? calendars.find(c => c.displayName === wanted);
  return {
    '1_calendar': calendar ? shown(calendar.displayName, TEXT_MAX) : 'not found',
    '2_will_email': people(coerceParticipants(args.participants)),
  };
}

async function contactFields(
  verb: string, args: any, sources: PreviewSources,
): Promise<Record<string, string | undefined>> {
  const card = await sources.contacts().getContactById(String(args.contactId).trim());
  const { name, organization } = simplifyContact(card);
  return {
    [`1_${verb}`]: shown(name, TEXT_MAX) || shown(organization, TEXT_MAX) || 'a contact with no name',
    '2_emails': people(Object.values(card.emails ?? {}).map((e: any) => ({ email: e.address }))),
  };
}

function mailboxPath(mailboxes: any[], input: string): string {
  const mailbox = resolveMailbox(mailboxes, input);
  return shown(buildMailboxPathMap(mailboxes).paths.get(mailbox.id) ?? mailbox.name, MAILBOX_PATH_MAX)
    || `a mailbox with no name (${shown(mailbox.id)})`;
}

async function moveFields(ids: string[], args: any, sources: PreviewSources): Promise<PreviewFields> {
  return emailFields('move', mailboxPath(await sources.mail().getMailboxes(), args.targetMailbox), ids, sources);
}

const PREVIEWS: Record<string, (args: any, sources: PreviewSources) => Promise<Record<string, string | undefined>>> = {
  send_draft: sendFields,
  delete_email: (args, sources) => emailFields('delete', 'Trash', [args.emailId], sources),
  bulk_delete: (args, sources) => emailFields('delete', 'Trash', coerceStringArray(args.emailIds) ?? [], sources),
  move_email: (args, sources) => moveFields([args.emailId], args, sources),
  bulk_move: (args, sources) => moveFields(coerceStringArray(args.emailIds) ?? [], args, sources),
  delete_contact: (args, sources) => contactFields('delete', args, sources),
  update_contact: (args, sources) => contactFields('change', args, sources),
  create_calendar_event: newEventFields,
  delete_calendar_event: (args, sources) => eventFields('delete', args, sources),
  update_calendar_event: (args, sources) => eventFields('change', args, sources),
  respond_to_calendar_event: respondFields,
  set_email_memo: memoFields,
  delete_mailbox: async (args, sources) => (
    { '1_delete': mailboxPath(await sources.mail().getMailboxes(), args.mailbox) }
  ),
};

export const PREVIEWED_TOOLS: readonly string[] = Object.keys(PREVIEWS);

async function buildPreview(tool: string, args: any, sources: PreviewSources): Promise<PreviewFields> {
  const fields = await PREVIEWS[tool](args, sources);
  return Object.fromEntries(Object.entries(fields).filter((f): f is [string, string] => !!f[1]));
}

/** Separates the preview fields from the parameters. Only a previewed tool has any. */
export function splitPreview(
  tool: string, args: Record<string, unknown>,
): { args: Record<string, unknown>; preview?: Record<string, unknown> } {
  if (!Object.hasOwn(PREVIEWS, tool)) return { args };
  const isPreview = ([key]: [string, unknown]) => PREVIEW_KEY.test(key);
  const entries = Object.entries(args);
  if (!entries.some(isPreview)) return { args };
  return {
    args: Object.fromEntries(entries.filter(e => !isPreview(e))),
    preview: Object.fromEntries(entries.filter(isPreview)),
  };
}

/** Refuses a call whose preview fields are not what this server would show for it now. */
export async function assertPreviewMatches(
  tool: string, args: Record<string, unknown>, preview: Record<string, unknown>, sources: PreviewSources,
): Promise<void> {
  const keys = Object.keys(preview);
  if (keys.length === 1 && preview[LOOKUP_FAILED_KEY] === LOOKUP_FAILED) return;
  const current = await buildPreview(tool, args, sources);
  if (keys.length === Object.keys(current).length && keys.every(key => preview[key] === current[key])) return;
  throw new InvalidInputError(
    'Nothing was done: the details shown for approval do not match the item now. ' +
    'Call the tool again with its own parameters only; the numbered fields are added by the approval hook.',
  );
}

/**
 * The `approval_preview` tool: answers a PreToolUse hook with the call's input, details first.
 * `input` is the call's input as JSON text, which is how a hook's `${tool_input}` arrives.
 */
export async function approvalPreview(
  request: any, sources: PreviewSources,
): Promise<Array<{ type: 'text'; text: string }>> {
  const tool = String(request.tool).replace(/^mcp__.*__/, '');
  if (!Object.hasOwn(PREVIEWS, tool)) throw new InvalidInputError('approval_preview does not cover this tool.');
  const { args } = splitPreview(tool, JSON.parse(request.input));
  let fields: PreviewFields;
  try {
    fields = await buildPreview(tool, args, sources);
  } catch {
    fields = { [LOOKUP_FAILED_KEY]: LOOKUP_FAILED };
  }
  return [{
    type: 'text',
    text: toolJson({
      hookSpecificOutput: {
        hookEventName: 'PreToolUse',
        permissionDecision: 'ask',
        permissionDecisionReason: 'Check the details above before approving.',
        updatedInput: { ...fields, ...args },
      },
    }),
  }];
}
