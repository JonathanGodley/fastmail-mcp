import { REJECT_BODY_EDITS_WITH_BODY } from './body-edits.js';
import type { BodyEdit, BodyEditsReceipt } from './body-edits.js';
import type { TokenJoin } from './body-joins.js';
import { describeUntrusted, InvalidInputError, joinCapped, parseAddress, requireNonEmpty, validateClearFields } from './coerce.js';
import { buildUnionParts } from './inline-images.js';
import type { UnionPart } from './inline-images.js';
import type { JmapClientMembers } from './jmap-client-members.js';
import type { AttachmentPart } from './jmap-draft-parts.js';
import { EMAIL_BODY_PROPERTIES } from './jmap-email-properties.js';
import { isWildcardIdentityEmail, rejectWildcardFromValue } from './jmap-identities.js';
import { isPlainResponseMap } from './jmap-set-results.js';

export type DraftEditClient = Pick<JmapClientMembers, 'findByExactRole' | 'getSession' | 'makeRequest' | 'getListResult'>;

export type UpdateDraftClient = Pick<JmapClientMembers,
  'getSession' | 'makeRequest' | 'getListResult' | 'refuseTrashedDraftEdit' | 'getMailboxes' | 'getIdentities'
  | 'bodyValueForType' | 'getMethodResult' | 'throwSingleSetError' | 'setErrorFor' | 'describeSetError' | 'readDraftParts'
  | 'readDraftBody'
>;

export interface UpdateDraftFields {
  to?: string[];
  cc?: string[];
  bcc?: string[];
  subject?: string;
  textBody?: string;
  htmlBody?: string;
  from?: string;
  replyTo?: string[];
  clearFields?: string[];
  attachments?: AttachmentPart[];
  removeAttachments?: string[];
  // Exact find/replace ops on the governing stored part, in place of a whole body.
  bodyEdits?: BodyEdit[];
  // Expand `{{signature}}` in the bodies this call writes. Absent means false; see the
  // token step in updateDraft for why the trigger is a flag, not the token's presence.
  expandSignature?: boolean;
  // The `bodyHash` a `get_email` of this draft returned. Required by every edit that
  // writes or clears a body.
  bodyHash?: string;
}

export interface UpdateDraftOptions {
  // Whether this server can attach anything at all. Changes only which repair a refusal
  // offers.
  attachmentsEnabled?: boolean;
}

/**
 * edit_draft's refusals that need neither the stored draft nor the network. updateDraft runs
 * them in its own order; editDraft also runs them before an upload, so none of them orphans a
 * blob. `attaching` stands for parts not uploaded yet.
 *
 * A provided-but-empty value is a loud error (almost always an accidental clobber); blanking
 * is done through clearFields. `from` is not clearable: a draft always has a sender.
 * `forwardedMessageId` is clearable but not settable.
 */
export function assertDraftEditValues(
  updates: {
    to?: string[]; cc?: string[]; bcc?: string[]; replyTo?: string[];
    subject?: string; textBody?: string; htmlBody?: string; from?: string;
    clearFields?: string[]; attachments?: unknown[]; removeAttachments?: string[];
    bodyEdits?: BodyEdit[];
  },
  attaching = false,
): void {
  if (updates.bodyEdits !== undefined && (
    updates.htmlBody !== undefined || updates.textBody !== undefined
    || (updates.clearFields ?? []).some((f) => f === 'htmlBody' || f === 'textBody')
  )) {
    throw new InvalidInputError(REJECT_BODY_EDITS_WITH_BODY);
  }
  const parsedFrom = updates.from ? parseAddress(updates.from) : undefined;
  if (parsedFrom && isWildcardIdentityEmail(parsedFrom.email)) {
    throw new InvalidInputError(rejectWildcardFromValue(parsedFrom.email));
  }
  const CLEARABLE = new Set(['to', 'cc', 'bcc', 'replyTo', 'subject', 'textBody', 'htmlBody', 'attachments', 'forwardedMessageId']); // NOT 'from'
  const SETTABLE = ['to', 'cc', 'bcc', 'replyTo', 'subject', 'textBody', 'htmlBody', 'from'] as const;
  const provided = new Set<string>(SETTABLE.filter(f => (updates as any)[f] !== undefined));
  // So validateClearFields refuses clear-then-append of attachments in one call.
  if (attaching || updates.attachments?.length || updates.removeAttachments?.length) provided.add('attachments');
  validateClearFields(updates.clearFields, CLEARABLE, provided);
  const clear = new Set(updates.clearFields ?? []);

  const clearHint = 'omit to leave it unchanged, or list it in clearFields to clear it';
  if (updates.subject  !== undefined && !clear.has('subject'))  requireNonEmpty(updates.subject,  'subject',  clearHint);
  if (updates.textBody !== undefined && !clear.has('textBody')) requireNonEmpty(updates.textBody, 'textBody', clearHint);
  if (updates.htmlBody !== undefined && !clear.has('htmlBody')) requireNonEmpty(updates.htmlBody, 'htmlBody', clearHint);
  if (updates.from     !== undefined) requireNonEmpty(updates.from, 'from'); // not clearable; no hint about clearFields
  for (const f of ['to', 'cc', 'bcc', 'replyTo'] as const) {
    if (updates[f] !== undefined && !clear.has(f) && updates[f]!.length === 0) {
      throw new InvalidInputError(`${f} cannot be empty; ${clearHint}`);
    }
  }
  // The body checks above are GUARDS ONLY: their trimmed return is discarded so stored
  // bodies keep their exact value.
}

// The body sizes of the draft an edit SAVED, in chars; `textDerived` when this edit derived
// the text part from the html.
export interface SavedBodySizes {
  htmlBodySize?: number;
  textBodySize?: number;
  textDerived?: true;
}

// updateDraft's result. Exactly ONE of destroyedOldDraftId / vanishedOldDraftId /
// orphanedOldDraftId is always set: the old copy's fate is never left unstated.
export interface UpdateDraftResult {
  id: string;
  // Present only on an edit that wrote or cleared a body.
  savedBodies?: SavedBodySizes;
  destroyedOldDraftId?: string;
  // The old copy was already gone when the destroy ran (`notFound`).
  vanishedOldDraftId?: string;
  orphanedOldDraftId?: string;
  // Why the destroy didn't happen. Set whenever orphanedOldDraftId is.
  orphanedOldDraftReason?: string;
  // What the edit did to the draft's embedded images (#13); present only when it did something.
  inlineImages?: { embedded: number; degraded: number; removed: number };
  // The hash the caller's NEXT edit has to pass, from a RE-READ of the saved draft, never
  // from the bytes sent. Exactly one of these two is present on an edit that wrote or cleared
  // a body; neither on a metadata-only edit, where the caller's hash is still current.
  bodyHash?: string;
  bodyHashWithheld?: string;
  // Present only when the edit was made with bodyEdits.
  bodyEdits?: BodyEditsReceipt;
  // The text either side of each sign-off expandSignature inserted.
  joins?: TokenJoin[];
  notes?: string[];
}

/**
 * edit_draft refuses a draft filed in Trash. A deleted draft keeps `$draft` there, and the
 * recreate carries the old copy's mailboxIds, so an edit would write the replacement into
 * Trash too. A draft filed anywhere else (draft_email's `mailbox`) stays editable.
 */
export function refuseTrashedDraftEdit(jmap: DraftEditClient, filing: any, mailboxes: any[]): void {
  const trash = jmap.findByExactRole(mailboxes, 'trash');
  if (!trash || !isPlainResponseMap(filing)) return;
  if (!(Object.prototype.hasOwnProperty.call(filing, trash.id) && filing[trash.id] === true)) return;
  const filedIn = Object.keys(filing)
    .filter(id => filing[id] === true)
    .map(id => {
      const mailbox = mailboxes.find(mb => mb?.id === id);
      const name = describeUntrusted(mailbox?.name);
      if (mailbox && name.trim() !== '') return `"${name}"`;
      return `${mailbox ? 'unnamed' : 'unknown'} mailbox (id: "${describeUntrusted(id)}")`;
    });
  throw new InvalidInputError(
    `This draft is in Trash, so it will not be edited (it is in: ${joinCapped(filedIn)}). ` +
    'Move it back to Drafts with move_email and edit it again.',
  );
}

/**
 * Re-read a just-saved draft's body parts WITH values, for the hash the result hands back.
 * `keywords` is required: without it `resolveDraftBodyHash` reads a non-draft and the hash
 * silently goes missing.
 */
export async function readDraftBody(jmap: DraftEditClient, emailId: string): Promise<any> {
  const session = await jmap.getSession();
  const response = await jmap.makeRequest({
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/get', {
        accountId: session.accountId,
        ids: [emailId],
        properties: ['id', 'keywords', 'textBody', 'htmlBody', 'bodyValues'],
        bodyProperties: [...EMAIL_BODY_PROPERTIES],
        fetchTextBodyValues: true,
        fetchHTMLBodyValues: true,
      }, 'getEmail']
    ]
  });
  const email = jmap.getListResult(response, 0)[0];
  if (!email) throw new Error(`the saved draft "${describeUntrusted(emailId)}" could not be read back`);
  return email;
}

/**
 * Re-read a draft's part listing (no values), to confirm what a just-saved draft carries.
 */
export async function readDraftParts(jmap: DraftEditClient, emailId: string): Promise<any[]> {
  const session = await jmap.getSession();
  const response = await jmap.makeRequest({
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/get', {
        accountId: session.accountId,
        ids: [emailId],
        properties: ['id', 'attachments', 'textBody', 'htmlBody'],
        bodyProperties: [...EMAIL_BODY_PROPERTIES],
      }, 'getEmail']
    ]
  });
  const email = jmap.getListResult(response, 0)[0];
  if (!email) throw new Error(`Email with ID "${describeUntrusted(emailId)}" not found`);
  return buildUnionParts(email).map((u: UnionPart) => u.part);
}
