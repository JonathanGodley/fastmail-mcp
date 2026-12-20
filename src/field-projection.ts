import { InvalidInputError, coerceStringArrayStrict, describeUntrustedAt, joinCapped } from './coerce.js';
import type { SimplifiedEmail } from './email-formatter.js';

// Caller-directed output projection for the email read tools (#69, #79).
//
// It runs AFTER simplifyEmail and is subtractive only, so every guarantee of the
// simplified shape holds for the fields that survive; `raw: true` is never projected.
// Dropping a field the caller excluded is not a "silently dropped promised field": the
// caller asked. The exceptions are the ride-along signals below.

// Typed Record<keyof SimplifiedEmail, true> so a field added to SimplifiedEmail without
// being added here is a compile error. Declaration order matches the interface, so the
// rejection message reads as a field list.
const EMAIL_FIELD_MAP: Record<keyof SimplifiedEmail, true> = {
  id: true,
  subject: true,
  from: true,
  date: true,
  sentAt: true,
  threadId: true,
  messageId: true,
  references: true,
  to: true,
  cc: true,
  bcc: true,
  replyTo: true,
  inReplyTo: true,
  isReply: true,
  forwardedMessageId: true,
  sourceEmailId: true,
  isRead: true,
  isFlagged: true,
  isDraft: true,
  isAnswered: true,
  isForwarded: true,
  mailboxes: true,
  roles: true,
  unresolvedMailboxIds: true,
  preview: true,
  listUnsubscribe: true,
  hasAttachment: true,
  bodyText: true,
  bodyHtml: true,
  bodyHtmlSize: true,
  bodyTextSize: true,
  bodyTextFromHtml: true,
  quotedBytesStripped: true,
  quotedStripSkipped: true,
  bodyTextUnavailable: true,
  bodyHash: true,
  bodyHashWithheld: true,
  blobId: true,
  size: true,
  keywords: true,
  memo: true,
  memoUnresolved: true,
  attachments: true,
};

export const EMAIL_FIELD_NAMES: readonly string[] = Object.keys(EMAIL_FIELD_MAP);

const EMAIL_FIELD_SET = new Set<string>(EMAIL_FIELD_NAMES);

// Longest caller-supplied field name echoed back in a rejection, so a pasted blob
// can't become the error message (mirrors the date-echo limit in coerce.ts).
const FIELD_ECHO_LIMIT = 40;

// Caller text: neutralised as well as bounded, so it cannot forge a line or close its "…".
function echoField(value: string): string {
  return describeUntrustedAt(value, FIELD_ECHO_LIMIT);
}

function validFieldList(): string {
  return `Valid fields: ${EMAIL_FIELD_NAMES.join(', ')}.`;
}

/**
 * Parse and validate the `fields` tool parameter into the set the formatters project
 * with, or undefined when the caller didn't ask for a projection.
 *
 * Every failure throws rather than falling back, because every quiet fallback here
 * returns the FULL response the caller was trying to avoid: `raw` with `fields` (raw
 * quietly winning would return the largest response with no signal, the #11 posture),
 * an unknown name (a typo would come back as an empty object), and an empty array
 * (a dynamically built list that came out empty, not a request for nothing).
 */
export function parseEmailFields(value: unknown, options?: { raw?: boolean }): Set<string> | undefined {
  if (value === undefined || value === null) return undefined;

  if (options?.raw) {
    throw new InvalidInputError(
      'fields cannot be combined with raw:true. raw returns the untransformed JMAP response, whose field names differ from the simplified ones fields selects (receivedAt not date, mailboxIds not mailboxes). Drop raw to project the simplified shape, or drop fields to get the raw response.',
    );
  }

  if (!Array.isArray(value) && typeof value !== 'string') {
    throw new InvalidInputError(
      `fields must be an array of simplified field names (a comma-separated string is also accepted), not ${typeof value}. ${validFieldList()}`,
    );
  }
  let names: string[];
  try {
    names = coerceStringArrayStrict(value, 'fields')!;
  } catch (err) {
    throw new InvalidInputError(`${(err as Error).message} ${validFieldList()}`);
  }

  if (names.length === 0) {
    throw new InvalidInputError(
      `fields cannot be empty; omit the parameter to get the default fields. ${validFieldList()}`,
    );
  }

  const selected = new Set<string>();
  const unknown: string[] = [];
  for (const name of names) {
    const trimmed = name.trim();
    if (EMAIL_FIELD_SET.has(trimmed)) {
      selected.add(trimmed);
    } else {
      unknown.push(`"${echoField(trimmed)}"`);
    }
  }

  if (unknown.length > 0) {
    throw new InvalidInputError(
      `Unknown field name(s) in fields: ${joinCapped(unknown)}. ${validFieldList()}`,
    );
  }

  return selected;
}

/**
 * True when the projection asks for the HTML body, so get_email can turn on includeHtml
 * without verbose; otherwise `fields: ["bodyHtml"]` would return `{}` (#69).
 */
export function wantsHtmlBody(fields: ReadonlySet<string> | undefined): boolean {
  return !!fields?.has('bodyHtml');
}

// The bodyText signals (#73) describe what happened TO the returned bodyText, so they ride
// along with it: a projected bodyText without its strip signal would read as verbatim.
// Attached by key presence, not truthiness, since quotedBytesStripped 0 is an answer.
const BODY_TEXT_SIGNALS = ['bodyTextFromHtml', 'quotedBytesStripped', 'quotedStripSkipped', 'bodyTextUnavailable'] as const;

// The draft body hash rides along with EITHER body field: a body without the token
// edit_draft demands is unusable for an edit. Both halves ride, and each rides with the
// other, so `fields: ["bodyHash"]` (which names no body, so no hash can be issued) returns
// the withheld reason naming the fields to add, rather than `{}`.
const BODY_HASH_SIGNALS = ['bodyHash', 'bodyHashWithheld'] as const;

/**
 * Keep only the projected fields of an already-simplified email; no field is invented.
 *
 * `unresolvedMailboxIds` rides along uninvited whenever `mailboxes` or `roles` is
 * projected: it is their degradation half, and dropping it would make a short
 * `mailboxes` array look complete (#53).
 */
export function projectEmail(
  email: SimplifiedEmail,
  fields: ReadonlySet<string> | undefined,
): Partial<SimplifiedEmail> {
  if (!fields) return email;

  const source = email as unknown as Record<string, unknown>;
  const projected: Record<string, unknown> = {};
  for (const key of Object.keys(source)) {
    if (fields.has(key)) projected[key] = source[key];
  }

  if (
    !fields.has('unresolvedMailboxIds') &&
    (fields.has('mailboxes') || fields.has('roles')) &&
    email.unresolvedMailboxIds?.length
  ) {
    projected.unresolvedMailboxIds = email.unresolvedMailboxIds;
  }
  // The same for memo: without it, a message whose memo could not be found reads as having none.
  if (fields.has('memo') && email.memoUnresolved) projected.memoUnresolved = true;

  if (fields.has('bodyText')) {
    for (const signal of BODY_TEXT_SIGNALS) {
      if (!fields.has(signal) && Object.prototype.hasOwnProperty.call(source, signal)) {
        projected[signal] = source[signal];
      }
    }
    // A converted or missing bodyText points at the HTML, so its size comes too (#250).
    if (
      !fields.has('bodyHtmlSize') &&
      email.bodyHtmlSize !== undefined &&
      (email.bodyTextFromHtml || email.bodyTextUnavailable !== undefined)
    ) {
      projected.bodyHtmlSize = email.bodyHtmlSize;
    }
  }

  if (fields.has('bodyText') || fields.has('bodyHtml') || BODY_HASH_SIGNALS.some((s) => fields.has(s))) {
    for (const signal of BODY_HASH_SIGNALS) {
      if (!fields.has(signal) && Object.prototype.hasOwnProperty.call(source, signal)) {
        projected[signal] = source[signal];
      }
    }
  }

  return projected as Partial<SimplifiedEmail>;
}

// Fields list_emails and search_emails return only when `fields` names them, so a list
// response keeps its default size; each is still a valid `fields` name.
export const LIST_OPT_IN_FIELDS: readonly (keyof SimplifiedEmail)[] = ['sentAt'];

/**
 * projectEmail for a bodiless (compact) result: list_emails, search_emails and a default
 * get_thread. Such a result carries bodyHtmlSize in place of bodyTextSize on a message with
 * no plain text, so a bodyTextSize sweep must not come back {} for one (#59, #250).
 */
export function projectCompactEmail(
  email: SimplifiedEmail,
  fields: ReadonlySet<string> | undefined,
): Partial<SimplifiedEmail> {
  const projected = projectEmail(email, fields);
  if (fields?.has('bodyTextSize') && email.bodyHtmlSize !== undefined) projected.bodyHtmlSize = email.bodyHtmlSize;
  return projected;
}

export function projectListEmail(
  email: SimplifiedEmail,
  fields: ReadonlySet<string> | undefined,
): Partial<SimplifiedEmail> {
  if (fields) return projectCompactEmail(email, fields);
  const projected: Partial<SimplifiedEmail> = { ...email };
  for (const key of LIST_OPT_IN_FIELDS) delete projected[key];
  return projected;
}
