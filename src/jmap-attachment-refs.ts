import { describeUntrusted, InvalidInputError } from './coerce.js';
import { cidKey } from './inline-images.js';

/**
 * An attachment resolved to the fields needed to reference or fetch its blob. `type` and
 * `name` are defaulted at resolution time, and `name` is the SANITIZED filename, safe as a
 * save name; the raw declared name is deliberately not carried.
 */
export interface AttachmentInfo {
  blobId: string;
  type: string;
  name: string;
  size?: number;
  /**
   * WHICH form of the caller's `attachmentId` matched (see resolveAttachmentRef).
   * Non-optional so a consumer that cares cannot forget to ask.
   */
  matchedBy: AttachmentRefMatch;
}

/** How resolveAttachmentRef matched a reference; `'index'` is the positional fallback. */
export type AttachmentRefMatch = 'partId' | 'blobId' | 'cid' | 'index';

export const ATTACHMENT_EMAIL_NOT_FOUND =
  'Email not found: that emailId matches no message. Pass an id from list_emails, search_emails or get_thread.';

/**
 * Resolve a download_attachment `attachmentId` against a message's part listing.
 *
 * Four input forms, in this fixed order: partId, blobId, `cid:<value>`, then a plain
 * entry number. Fastmail's partIds ARE digit strings, so a part always wins over an index.
 *
 * Malformed INPUT throws; a well-formed reference that matches nothing returns undefined.
 *
 * WHICH form matched is returned because uploadAttachments refuses the positional form (a
 * shifted listing would bake the wrong file into a draft). Decide from what the resolver
 * DID, never from how the string looks: a partId of "2" is a real part.
 */
export function resolveAttachmentRef(parts: any[], attachmentId: string): { part: any; matchedBy: AttachmentRefMatch } | undefined {
  const byPartId = parts.find((p: any) => p?.partId === attachmentId);
  if (byPartId) return { part: byPartId, matchedBy: 'partId' };

  // First match, deliberately NOT rejected when several parts share the blobId: blobs are
  // content-addressed, so the bytes are identical. Ambiguity is rejected only for cid,
  // where two parts sharing a Content-ID are different content.
  const byBlobId = parts.find((p: any) => p?.blobId === attachmentId);
  if (byBlobId) return { part: byBlobId, matchedBy: 'blobId' };

  if (/^cid:/i.test(attachmentId)) {
    // First occurrence only: `cid:cid:x` names the Content-ID "cid:x".
    const literal = attachmentId.slice('cid:'.length);
    if (!literal) {
      throw new InvalidInputError(
        'attachmentId "cid:" names no Content-ID. Pass cid:<value> using the cid from ' +
        'get_email, or the part\'s blobId or partId from get_email_attachments.'
      );
    }
    // LITERAL first, decoded only as a fallback. The handle round-trips from get_email's
    // verbatim `cid` echo, so decoding first would break pasting back a cid that really
    // does contain a percent escape. Ambiguity WITHIN a stage is rejected, never guessed.
    const ambiguous = () => new InvalidInputError(
      `attachmentId "cid:${describeUntrusted(literal)}" matches more than one part. ` +
      'Pass the part\'s blobId or partId from get_email_attachments instead.'
    );
    const literalMatches = parts.filter((p: any) => p?.cid === literal);
    if (literalMatches.length > 1) throw ambiguous();
    if (literalMatches.length === 1) return { part: literalMatches[0], matchedBy: 'cid' };

    const decoded = cidKey(attachmentId);
    if (decoded !== literal) {
      const decodedMatches = parts.filter((p: any) => p?.cid === decoded);
      if (decodedMatches.length > 1) throw ambiguous();
      if (decodedMatches.length === 1) return { part: decodedMatches[0], matchedBy: 'cid' };
    }
    return undefined;
  }

  if (/^\d+$/.test(attachmentId)) {
    const part = parts[Number(attachmentId)];
    return part ? { part, matchedBy: 'index' } : undefined;
  }

  // Anything parseInt would swallow as a number ("3a", "-1") is an input error, never an
  // index into the list.
  if (!Number.isNaN(Number.parseInt(attachmentId, 10))) {
    throw new InvalidInputError(
      `attachmentId "${describeUntrusted(attachmentId)}" is not a usable attachment reference. ` +
      'Pass a partId or blobId from get_email_attachments, cid:<value> for an embedded ' +
      'image, or a plain entry number (0, 1, 2, ...) counting from the start of that listing.'
    );
  }

  return undefined;
}
