import { ErrorCode, McpError } from '@modelcontextprotocol/sdk/types.js';
import { coerceRecipients, coerceStringArrayStrict, coerceAttachments, coerceBodyEdits, coerceBool, InvalidInputError } from './coerce.js';
import type { AttachmentSpec, RecipientField } from './coerce.js';
import { assertBodyInputs } from './body-format.js';
import type { BodyEdit } from './body-edits.js';
import { rejectMissingBodyHash } from './inline-notes.js';
import type { UploadAttachmentsOptions } from './jmap-attachment-uploads.js';
import { assertDraftEditValues } from './jmap-draft-edit.js';
import type { UpdateDraftResult } from './jmap-draft-edit.js';
import type { AttachmentPart } from './jmap-draft-parts.js';

/** The client surface editDraft needs; JmapClient satisfies it structurally. */
export interface EditDraftClient {
  uploadAttachments(
    specs: AttachmentSpec[],
    attachDir: string | undefined,
    allowBlobAttach: boolean,
    options?: UploadAttachmentsOptions,
  ): Promise<AttachmentPart[]>;
  updateDraft(
    emailId: string,
    updates: {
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
      bodyEdits?: BodyEdit[];
      expandSignature?: boolean;
      bodyHash?: string;
    },
    options?: { attachmentsEnabled?: boolean },
  ): Promise<UpdateDraftResult>;
}

export interface EditDraftResult extends UpdateDraftResult {
  /** The recipients now stored in each field whose value was split or collapsed on reading. */
  recipients?: Partial<Record<RecipientField, string[]>>;
}

/**
 * Orchestrate edit_draft: coerce the caller's fields, upload/resolve any attachments, then
 * apply the edit.
 *
 * attachDir and allowBlobAttach are resolved by the caller, so this reads no environment.
 * Together they say which attachment sources are accepted, and so whether a refusal may
 * suggest supplying a missing embedded image through `attachments` at all.
 *
 * Unlike the compose paths, NO inline decision is made here: an edit's shipping body is only
 * settled inside updateDraft (the caller's html merged with the draft's own), so that is
 * where a supplied Content-ID is matched against the body and marked.
 */
export async function editDraft(
  args: any,
  client: EditDraftClient,
  attachDir: string | undefined,
  allowBlobAttach: boolean,
): Promise<EditDraftResult> {
  const a = args ?? {};
  const { emailId, from, subject, textBody, htmlBody, bodyHash } = a;
  const lists = coerceRecipients(a);
  const { to, cc, bcc, replyTo } = lists;
  const clearFields = coerceStringArrayStrict(a.clearFields, 'clearFields');
  const removeAttachments = coerceStringArrayStrict(a.removeAttachments, 'removeAttachments');
  // coerceBool refuses a value it cannot read (like "garbage"), and an absent value reads as
  // false, which stores the body exactly as written rather than rewriting it unasked.
  //
  // READ OFF `args?.` RATHER THAN THE `a` ALIAS, and leave it that way. The lenient-boolean
  // guard in tool-schema-lenient-input.test.ts matches `!!expandSignature` and `!!args?.expandSignature`
  // but not `!!a.expandSignature`, so tidying this back to the alias would put any future
  // bare-`!!` read of it outside the only check that looks for one.
  const expandSignature = coerceBool(args?.expandSignature, 'expandSignature') === true;
  if (!emailId) {
    throw new McpError(ErrorCode.InvalidParams, 'emailId is required');
  }

  // Ordering belt only: updateDraft runs the same check and is authoritative. Here it
  // refuses a malformed body before any attachment is uploaded. It stays ABOVE the
  // attachment coercion, as in draft_email, so both tools report the same first error on
  // identical input.
  assertBodyInputs(a);
  const bodyEdits = coerceBodyEdits(a.bodyEdits);

  const specs = coerceAttachments(a.attachments);
  // updateDraft owns the refusal order (body-shape guards first) but runs after the upload.
  // A call that would upload runs every refusal that needs no network here first, so none
  // of them orphans the uploaded blobs.
  //
  // What still runs after the upload leaves those blobs unreferenced: the refusals that need
  // the stored draft (not found, not a draft, in Trash, a stale bodyHash, a body-shape guard)
  // and an unverified from, which needs Identity/get. Accepted: nothing can reach the blobs,
  // hoisting would repeat the draft read or the identity read on every attaching edit, and
  // RFC 8620 section 6 lets a server delete an unreferenced blob after an hour (whether
  // Fastmail does is not verified).
  if (specs?.length) {
    assertDraftEditValues({ to, cc, bcc, replyTo, subject, textBody, htmlBody, from, clearFields, removeAttachments, bodyEdits }, true);
    const touchesBody = textBody !== undefined || htmlBody !== undefined || bodyEdits !== undefined
      || (clearFields ?? []).some((f) => f === 'textBody' || f === 'htmlBody');
    if (touchesBody && (typeof bodyHash !== 'string' || bodyHash.trim() === '')) {
      throw new InvalidInputError(rejectMissingBodyHash());
    }
  }
  const attachments = specs?.length
    ? await client.uploadAttachments(specs, attachDir, allowBlobAttach)
    : undefined;

  const result = await client.updateDraft(emailId, {
    to,
    cc,
    bcc,
    from,
    subject,
    textBody,
    htmlBody,
    replyTo,
    clearFields,
    attachments,
    removeAttachments,
    bodyEdits,
    expandSignature,
    bodyHash,
  }, {
    attachmentsEnabled: !!attachDir || allowBlobAttach,
  });
  return lists.reread
    ? { ...result, recipients: Object.fromEntries(lists.reread.map((field) => [field, lists[field]])) }
    : result;
}
