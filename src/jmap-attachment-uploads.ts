import type { FileHandle } from 'fs/promises';
import { basename } from 'path';
import { describeUntrusted, echoPath, InvalidInputError, PathAccessError } from './coerce.js';
import type { AttachmentSpec } from './coerce.js';
import type { AttachmentInfo } from './jmap-attachment-refs.js';
import type { JmapClientMembers } from './jmap-client-members.js';
import type { AttachmentPart } from './jmap-draft-parts.js';
import { fillUrlTemplate } from './jmap-session.js';
import { validateFastmailUrl } from './url-validation.js';

export type AttachmentUploadsClient = Pick<JmapClientMembers, 'getSession' | 'auth' | 'getAttachmentInfo' | 'safeReadPath' | 'uploadBlob'>;

/** How a compose path wants freshly uploaded files dispositioned. */
export interface UploadAttachmentsOptions {
  /**
   * The Content-IDs the message being composed actually displays.
   *
   * A file whose Content-ID is in this set is marked `inline`; anything else is a regular
   * attachment. Only the caller knows what html will ship; see uploadAttachments.
   */
  inlineCids?: ReadonlySet<string>;
}

// Extension -> MIME map for the Content-Type we POST when the caller omits one. A missing
// entry falls back to application/octet-stream, which is not harmless for every type: a
// receiving client decides from text/calendar and message/rfc822 whether to render an
// invitation or a forwarded message (draft_email's asAttachment .eml) inline.
const EXT_CONTENT_TYPES: Record<string, string> = {
  pdf: 'application/pdf',
  png: 'image/png',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  gif: 'image/gif',
  webp: 'image/webp',
  svg: 'image/svg+xml',
  doc: 'application/msword',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  xls: 'application/vnd.ms-excel',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  ppt: 'application/vnd.ms-powerpoint',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  zip: 'application/zip',
  txt: 'text/plain',
  md: 'text/markdown',
  csv: 'text/csv',
  json: 'application/json',
  html: 'text/html',
  ics: 'text/calendar',
  eml: 'message/rfc822',
};

function guessContentType(path: string): string {
  const ext = basename(path).split('.').pop()?.toLowerCase() ?? '';
  return EXT_CONTENT_TYPES[ext] ?? 'application/octet-stream';
}

// RFC 2045 token grammar for type/subtype. A positive grammar closes header injection via
// the Content-Type we POST. MIME parameters ("; charset=utf-8") are intentionally not
// accepted: only the type/subtype is needed to upload a blob.
const MIME_TYPE_PATTERN = /^[A-Za-z0-9!#$%&'*+.^_`|~-]+\/[A-Za-z0-9!#$%&'*+.^_`|~-]+$/;

function validateContentType(value: string, index: number): string {
  const v = value.trim();
  if (v.length > 255 || !MIME_TYPE_PATTERN.test(v)) {
    throw new PathAccessError(`attachments[${index}] has an invalid contentType "${describeUntrusted(value)}". Use a MIME type like application/pdf.`);
  }
  return v;
}

// The opt-in gate for attaching content that is ALREADY in the account. InvalidInputError,
// not PathAccessError: no filesystem path is involved on these sources.
function assertBlobAttachEnabled(allowBlobAttach: boolean, index: number, source: string): void {
  if (allowBlobAttach) return;
  throw new InvalidInputError(
    `attachments[${index}] attaches by ${source}, which is disabled. ` +
    'Set FASTMAIL_ALLOW_BLOB_ATTACH=true to allow attaching content already in the account, then restart the server to enable it.'
  );
}

// Per-file / aggregate fail-fast guards. NOT authoritative — Fastmail's own ceiling
// governs; these just bound the in-memory read and reject obviously-too-large inputs
// before we upload. The per-file cap also bounds the fd read in uploadAttachments.
export const MAX_ATTACHMENT_BYTES = 25 * 1024 * 1024;
export const MAX_TOTAL_ATTACHMENT_BYTES = 45 * 1024 * 1024;

/**
 * Upload a single blob and return its server-assigned blobId. Deliberately NOT
 * getAuthHeaders() (it hardcodes application/json) and NOT a JSON body. The returned
 * `type` echoes the Content-Type sent; the server does not sniff content.
 */
export async function uploadBlob(jmap: AttachmentUploadsClient, data: Buffer, contentType: string): Promise<{ blobId: string; type: string; size: number }> {
  const session = await jmap.getSession();
  if (!session.uploadUrl) {
    throw new Error('Upload capability not available in session');
  }

  const maxSize = session.capabilities?.['urn:ietf:params:jmap:core']?.maxSizeUpload;
  if (typeof maxSize === 'number' && data.length > maxSize) {
    // Caller-fixable, so not InternalError, which would invite a doomed retry.
    throw new InvalidInputError(`Attachment is ${data.length} bytes; the server's upload limit is ${maxSize} bytes`);
  }

  const url = fillUrlTemplate(session.uploadUrl, { '{accountId}': session.accountId });
  // Re-validate after substitution, as in downloadUrlFor.
  validateFastmailUrl(url, 'uploadUrl', jmap.auth.getAllowUnsafe());

  // `new Uint8Array(data)` copies into a Uint8Array<ArrayBuffer>, which fetch's BodyInit
  // accepts where a Buffer view is not, so no `any` is needed.
  const response = await fetch(url, {
    method: 'POST',
    headers: {
      'Authorization': jmap.auth.getAuthHeaders()['Authorization'],
      'Content-Type': contentType,
    },
    body: new Uint8Array(data),
    // Never follow a redirect with the token (see fetchAttachmentBuffer).
    redirect: 'error',
  });

  if (!response.ok) {
    throw new Error(`Blob upload failed: ${response.status} ${response.statusText}`);
  }

  const result = await response.json() as any;
  if (!result || typeof result.blobId !== 'string') {
    throw new Error('Blob upload returned no blobId');
  }
  // A size mismatch is a truncated upload: fail rather than attach a corrupt file.
  if (typeof result.size === 'number' && result.size !== data.length) {
    throw new Error(`Blob upload size mismatch: sent ${data.length} bytes, server stored ${result.size}.`);
  }
  return { blobId: result.blobId, type: result.type || contentType, size: result.size ?? data.length };
}

/**
 * Turn each attachment spec into the JMAP attachment part to splat into an Email.
 *
 * THREE SOURCES, TWO GATES, per SOURCE not per call: `path` reads local disk and stays
 * behind `attachDir` (FASTMAIL_ATTACH_DIR, re-checked here as well as in safeReadPath);
 * `blobId` and `emailId`+`attachmentId` reference content already in the account and are
 * gated on `allowBlobAttach` (FASTMAIL_ALLOW_BLOB_ATTACH).
 *
 * The size caps apply to local reads ONLY; a referenced blob is never read client-side
 * (docs/security-model.md).
 *
 * Each part is a FRESH literal, never the carriedAttachments shape, whose server-set
 * `size` a strict server rejects.
 *
 * `inline` only when `inlineCids` says the body displays that Content-ID: Fastmail fails
 * the whole create with invalidProperties:["htmlBody"] on an inline part with no html
 * body. The Content-ID is kept either way, so a later edit can add the html.
 */
export async function uploadAttachments(
  jmap: AttachmentUploadsClient,
  specs: AttachmentSpec[],
  attachDir: string | undefined,
  allowBlobAttach: boolean,
  options: UploadAttachmentsOptions = {},
): Promise<AttachmentPart[]> {
  // Two passes, so a validation failure anywhere orphans NO blobs (a mid-upload network
  // failure still can; Fastmail garbage-collects them). Entries stay in SPEC ORDER: the
  // compose paths map parts back onto specs by position.
  const inlineCids = options.inlineCids;
  type PreparedFile = { kind: 'file'; handle: FileHandle; size: number; contentType: string; name: string; file: string; cid?: string };
  type PreparedRef = { kind: 'ref'; blobId: string; type: string; name: string; cid?: string };
  const prepared: (PreparedFile | PreparedRef)[] = [];
  try {
    let totalBytes = 0;
    for (let i = 0; i < specs.length; i++) {
      const spec = specs[i];
      const callerType = spec.contentType ? validateContentType(spec.contentType, i) : undefined;

      if (spec.blobId !== undefined) {
        assertBlobAttachEnabled(allowBlobAttach, i, 'blobId');
        prepared.push({
          kind: 'ref',
          blobId: spec.blobId,
          // A blob has no metadata to ask for. Not probed either: an unknown blobId fails
          // the Email/set loudly.
          type: callerType ?? guessContentType(spec.name as string),
          name: spec.name as string,
          cid: spec.cid,
        });
        continue;
      }

      if (spec.emailId !== undefined) {
        assertBlobAttachEnabled(allowBlobAttach, i, 'emailId + attachmentId');
        // Adds the item index; wrapped by CLASS so a transport failure is not relabelled.
        let info: AttachmentInfo;
        try {
          info = await jmap.getAttachmentInfo(spec.emailId, spec.attachmentId as string);
        } catch (e) {
          if (e instanceof InvalidInputError) {
            throw new InvalidInputError(
              `attachments[${i}] names emailId "${describeUntrusted(spec.emailId)}" and attachmentId ` +
              `"${describeUntrusted(spec.attachmentId as string)}". ${e.message}`
            );
          }
          throw e;
        }
        // Refused ONLY on the way out, where a shifted position mails the wrong file.
        // Decided from what the resolver did, never from whether the string looks numeric.
        if (info.matchedBy === 'index') {
          throw new InvalidInputError(
            `attachments[${i}] resolved attachmentId "${describeUntrusted(spec.attachmentId as string)}" only as an entry number in the part listing. ` +
            'An entry number moves whenever the listing does, and this attaches the file to mail you may then send. ' +
            'Pass the partId or blobId from get_email_attachments instead.'
          );
        }
        prepared.push({
          kind: 'ref',
          blobId: info.blobId,
          type: callerType ?? info.type,
          name: spec.name ?? info.name,
          cid: spec.cid,
        });
        continue;
      }

      // Not trusted to coerceAttachments: a future source falling through here would
      // attach the attach root itself, a file the caller never named.
      if (typeof spec.path !== 'string') {
        throw new InvalidInputError(
          `attachments[${i}] names no source this server can attach. ` +
          "Give exactly one of: 'path', 'blobId', or 'emailId' + 'attachmentId'."
        );
      }

      if (!attachDir) {
        throw new PathAccessError(
          'Sending attachments is disabled. Set FASTMAIL_ATTACH_DIR to the directory attachable files live in, then restart the server to enable it.'
        );
      }
      const path = spec.path;
      const contentType = callerType ?? guessContentType(path);
      const { handle, size } = await jmap.safeReadPath(path, attachDir);
      // Push BEFORE the size checks so the finally closes this handle even if a cap throws.
      prepared.push({ kind: 'file', handle, size, contentType, name: spec.name ?? basename(path), file: basename(path), cid: spec.cid });
      if (size > MAX_ATTACHMENT_BYTES) {
        throw new PathAccessError(
          // basename is still caller text, so it is echoed like the rest.
          `attachments[${i}] ("${echoPath(basename(path))}") is ${size} bytes, over the ${MAX_ATTACHMENT_BYTES}-byte per-file guard. Fastmail's own limit ultimately governs.`
        );
      }
      totalBytes += size;
      if (totalBytes > MAX_TOTAL_ATTACHMENT_BYTES) {
        throw new PathAccessError(
          `attachments total exceeds the ${MAX_TOTAL_ATTACHMENT_BYTES}-byte fail-fast guard. Fastmail's own limit ultimately governs.`
        );
      }
    }

    const parts: AttachmentPart[] = [];
    for (const o of prepared) {
      const disposition = o.cid && inlineCids?.has(o.cid) ? 'inline' : 'attachment';
      if (o.kind === 'ref') {
        parts.push({
          blobId: o.blobId,
          type: o.type,
          name: o.name,
          disposition,
          ...(o.cid && { cid: o.cid }),
        });
        continue;
      }
      // Bounded read, never read-then-check, which would buffer an oversize file first.
      // A read may return fewer bytes than asked, so loop. A file whose length is no longer
      // the size taken at the stat (it shrank, or grew) is refused rather than uploaded cut.
      const changed = (found: string) => new PathAccessError(
        `The attachment "${echoPath(o.file)}" ${found} than the ${o.size} bytes it had when checked; ` +
        'it changed while being read. Nothing was uploaded for it. Try again once the file is complete.'
      );
      const buffer = Buffer.alloc(o.size);
      let filled = 0;
      while (filled < o.size) {
        const { bytesRead } = await o.handle.read(buffer, filled, o.size - filled, filled);
        if (bytesRead === 0) throw changed(`could be read for only ${filled} bytes, fewer`);
        filled += bytesRead;
      }
      const { bytesRead: beyond } = await o.handle.read(Buffer.alloc(1), 0, 1, o.size);
      if (beyond > 0) throw changed('is now longer');

      const uploaded = await jmap.uploadBlob(buffer, o.contentType);
      parts.push({
        blobId: uploaded.blobId,
        type: uploaded.type,
        name: o.name,
        disposition,
        ...(o.cid && { cid: o.cid }),
      });
    }
    return parts;
  } finally {
    for (const o of prepared) if (o.kind === 'file') await o.handle.close().catch(() => {});
  }
}
