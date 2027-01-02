// unlink is a security control, not a convenience: the exclusive-create download
// path removes the file it just refused to trust before rewriting it.
import { mkdir, unlink, writeFile } from 'fs/promises';
import { dirname } from 'path';
import { describeUntrusted, InvalidInputError } from './coerce.js';
import { buildUnionParts, sanitizeDownloadFilename } from './inline-images.js';
import { ATTACHMENT_EMAIL_NOT_FOUND, resolveAttachmentRef } from './jmap-attachment-refs.js';
import type { AttachmentInfo } from './jmap-attachment-refs.js';
import type { JmapClientMembers } from './jmap-client-members.js';
import { EMAIL_BODY_PROPERTIES } from './jmap-email-properties.js';
import type { JmapRequest } from './jmap-protocol.js';
import { fillUrlTemplate } from './jmap-session.js';
import { validateFastmailUrl } from './url-validation.js';

export type AttachmentDownloadsClient = Pick<JmapClientMembers,
  'getSession' | 'makeRequest' | 'getListResult' | 'auth' | 'downloadUrlFor' | 'getAttachmentInfo' | 'safeWritePath'
  | 'fetchAttachmentBuffer'
>;

// `attachments` is the full part listing (JMAP attachments plus media parts routed into
// the body lists), the basis every download index counts from. `rawAttachments` is the
// untouched JMAP array for `raw` mode (#13). `omittedFromRaw` is counted by MEMBERSHIP,
// not by subtracting lengths, which under-reports on a shared blobId or a null entry.
export interface EmailAttachmentsResult {
  attachments: any[];
  rawAttachments: any[];
  omittedFromRaw: number;
}

export async function getEmailAttachments(jmap: AttachmentDownloadsClient, emailId: string): Promise<EmailAttachmentsResult> {
  const session = await jmap.getSession();

  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/get', {
        accountId: session.accountId,
        ids: [emailId],
        // The body lists too: an embedded image can be routed there instead of into
        // `attachments` (RFC 8621 §4.1.4, #13).
        properties: ['attachments', 'textBody', 'htmlBody'],
        // Pinned, so telling inline parts apart never rides on a server default.
        bodyProperties: [...EMAIL_BODY_PROPERTIES],
      }, 'getAttachments']
    ]
  };

  const response = await jmap.makeRequest(request);
  const email = jmap.getListResult(response, 0)[0];
  if (!email) throw new InvalidInputError(ATTACHMENT_EMAIL_NOT_FOUND);
  const attachments = buildUnionParts(email).map((u) => u.part);
  const rawAttachments = email.attachments || [];
  // buildUnionParts yields the server's own part objects, so identity is an exact
  // membership test for "this part is not in the JMAP attachments array".
  const inRaw = new Set<any>(rawAttachments);
  return {
    attachments,
    rawAttachments,
    omittedFromRaw: attachments.filter((part) => !inRaw.has(part)).length,
  };
}

/**
 * Resolve an attachment reference (precedence: resolveAttachmentRef) to its blob
 * metadata.
 *
 * The SINGLE attachment-resolution path: every consumer resolves here once and passes
 * the result on, so metadata and bytes never come from two different reads.
 *
 * Every failure here is caller-fixable, so InvalidInputError; callers add context but
 * never reclassify. A transport failure stays a plain Error.
 */
export async function getAttachmentInfo(jmap: AttachmentDownloadsClient, emailId: string, attachmentId: string): Promise<AttachmentInfo> {
  const session = await jmap.getSession();

  // Body lists too, as in getEmailAttachments (#13).
  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/get', {
        accountId: session.accountId,
        ids: [emailId],
        properties: ['attachments', 'textBody', 'htmlBody'],
        bodyProperties: [...EMAIL_BODY_PROPERTIES],
      }, 'getEmail']
    ]
  };

  const response = await jmap.makeRequest(request);
  const email = jmap.getListResult(response, 0)[0];

  if (!email) throw new InvalidInputError(ATTACHMENT_EMAIL_NOT_FOUND);

  const parts = buildUnionParts(email).map((u) => u.part);
  const resolved = resolveAttachmentRef(parts, attachmentId);

  if (!resolved) {
    throw new InvalidInputError(
      `Attachment not found: attachmentId "${describeUntrusted(attachmentId)}" matches no part of that message. ` +
      'List its parts with get_email_attachments and pass a partId or blobId from it.'
    );
  }
  const attachment = resolved.part;

  // Here, not at URL build, so it covers every consumer and keeps `blobId` non-optional.
  if (!attachment.blobId) {
    throw new InvalidInputError(
      'That part has no downloadable content: it carries no blobId. ' +
      'Pick a part from get_email_attachments that has one.'
    );
  }

  return {
    blobId: attachment.blobId,
    type: attachment.type || 'application/octet-stream',
    // Sender-supplied and possibly used as a save name: sanitized once, at resolution.
    name: sanitizeDownloadFilename(attachment.name),
    size: attachment.size,
    matchedBy: resolved.matchedBy,
  };
}

/**
 * Build the blob download URL for an ALREADY-resolved attachment, which keeps
 * resolution single (see getAttachmentInfo).
 */
export async function downloadUrlFor(jmap: AttachmentDownloadsClient, info: AttachmentInfo): Promise<string> {
  const session = await jmap.getSession();

  const downloadUrl = session.downloadUrl;
  if (!downloadUrl) {
    throw new Error('Download capability not available in session');
  }

  const url = fillUrlTemplate(downloadUrl, {
    '{accountId}': session.accountId,
    '{blobId}': info.blobId,
    '{type}': encodeURIComponent(info.type),
    '{name}': encodeURIComponent(info.name),
  });

  // Re-validate after substitution: the session-time check saw only the template, and a
  // placeholder value could rewrite the origin the bearer token goes to.
  validateFastmailUrl(url, 'downloadUrl', jmap.auth.getAllowUnsafe());

  return url;
}

export async function downloadAttachment(jmap: AttachmentDownloadsClient, emailId: string, attachmentId: string): Promise<string> {
  return jmap.downloadUrlFor(await jmap.getAttachmentInfo(emailId, attachmentId));
}

/**
 * Fetch an attachment's bytes into memory, with the metadata from the same resolution.
 */
export async function fetchAttachmentBuffer(jmap: AttachmentDownloadsClient, emailId: string, attachmentId: string): Promise<{ buffer: Buffer; url: string } & AttachmentInfo> {
  const info = await jmap.getAttachmentInfo(emailId, attachmentId);
  const url = await jmap.downloadUrlFor(info);

  const response = await fetch(url, {
    headers: { 'Authorization': jmap.auth.getAuthHeaders()['Authorization'] },
    // Never follow a redirect on a token-bearing request: an allowlisted host that
    // 3xx-redirects cross-origin would otherwise source the attachment body from an
    // unvalidated host, with the bearer token replayed to it.
    redirect: 'error',
  });

  if (!response.ok) {
    throw new Error(`Download failed: ${response.status} ${response.statusText}`);
  }

  return { buffer: Buffer.from(await response.arrayBuffer()), url, ...info };
}

export async function downloadAttachmentToFile(jmap: AttachmentDownloadsClient, emailId: string, attachmentId: string, savePath: string, downloadDir?: string): Promise<{ url: string; bytesWritten: number; savedPath: string; replaced: boolean }> {
  // Checked before the slow fetch, so a bad path fails fast.
  await jmap.safeWritePath(savePath, downloadDir);
  const { buffer, url } = await jmap.fetchAttachmentBuffer(emailId, attachmentId);

  // Re-validated after the fetch (a symlink may have been swapped in), then O_EXCL. On
  // EEXIST the rewrite ALSO uses 'wx': a default flag would reopen the symlink window the
  // unlink just created.
  const safePath = await jmap.safeWritePath(savePath, downloadDir);
  await mkdir(dirname(safePath), { recursive: true });
  let replaced = false;
  try {
    await writeFile(safePath, buffer, { flag: 'wx' });
  } catch (e: any) {
    if (e?.code !== 'EEXIST') throw e;
    await jmap.safeWritePath(savePath, downloadDir); // refuses a symlink at the target
    await unlink(safePath);
    await writeFile(safePath, buffer, { flag: 'wx' });
    replaced = true;
  }

  return { url, bytesWritten: buffer.length, savedPath: safePath, replaced };
}
