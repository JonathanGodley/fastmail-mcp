import { buildBodyParts, htmlHasVisibleContent, normalizeBodies } from './body-format.js';
import { classifyPartType, collectDraftBodyParts, draftInterleavedTextType, draftPartKey, isTextBodyType } from './body-hash.js';
import { describeUntrusted, InvalidInputError, joinCapped, PathAccessError } from './coerce.js';
import { sanitizeQuoteHtml } from './inline-images.js';

// A JMAP Email "attachment" body part referencing an uploaded blob. A carried
// (re-referenced) part may also pass through cid/disposition from the existing draft.
export interface AttachmentPart {
  blobId: string;
  type: string;
  name?: string;
  disposition?: string;
  cid?: string;
}

// ---------------------------------------------------------------------------
// The draft-edit part model: body shape, removals, carry (#13)
// ---------------------------------------------------------------------------

// The part-identity rule (`draftPartKey`) and the part classifiers live in body-hash.ts, so
// the body-shape check and the body hash agree on what counts as one part.

// The non-text body parts the recreate can reproduce: the media three RFC 8621 §4.1.4
// routes into a body list, plus message/rfc822, which draft_email writes itself (an
// asAttachment forward). Anything else has no flat-property spelling.
function isCarriableBodyType(type: string): boolean {
  return /^(?:image|audio|video)\//.test(type) || type === 'message/rfc822';
}

export interface DraftBodyShape {
  // A part the recreate cannot reproduce, with whether it is media (which decides the
  // wording — "a media part" reads wrong for a calendar attachment).
  uncarriablePart?: { part: any; isMedia: boolean };
  // Set when two DISTINCT parts of one text type sit in the body lists: the Apple Mail
  // text-image-text layout, whose ordering a flat rebuild cannot express (issue #85).
  interleavedTextType?: string;
}

/**
 * Decide whether a draft's body is a shape the immutable-email recreate can rebuild.
 *
 * The interleaved half is `draftInterleavedTextType` in body-hash.ts, shared with the read
 * that issues a `bodyHash`.
 *
 * Deduping FIRST is load-bearing: a single-format draft lists its one text part under both
 * textBody and htmlBody. A typeless part is left alone, since the body reader treats it as
 * body text.
 */
export function classifyDraftBodyShape(email: any): DraftBodyShape {
  const lists = [email?.textBody, email?.htmlBody].filter(Array.isArray) as any[][];
  const seen = new Set<string>();
  const shape: DraftBodyShape = {};
  let index = 0;

  const interleaved = draftInterleavedTextType(email);
  if (interleaved) shape.interleavedTextType = interleaved;

  for (const list of lists) {
    for (const part of list) {
      if (!part) continue;
      const key = draftPartKey(part, index++);
      if (seen.has(key)) continue;
      seen.add(key);

      const type = classifyPartType(part.type);
      if (!type || isTextBodyType(type)) continue;

      const carriable = isCarriableBodyType(type)
        && typeof part.blobId === 'string' && part.blobId !== '';
      if (!carriable && !shape.uncarriablePart) {
        shape.uncarriablePart = { part, isMedia: /^(?:image|audio|video)\//.test(type) };
      }
    }
  }

  return shape;
}

/**
 * The blank body part a send would ship, named by the body field a caller would fix.
 *
 * Reads the DEDUPLICATED part set whole rather than selecting one part per format, so part
 * order cannot hide a blank one. "Displays" is the same rule the read and the hash use.
 *
 * A part with no stored value is not blank (the draft has no body in that format); blank
 * means a present value that renders to nothing.
 *
 * htmlBody is answered first: an empty text/html part SHADOWS a real text/plain
 * alternative (RFC 2046, clients render the richest one).
 */
export function findBlankBodyPart(email: any): 'htmlBody' | 'textBody' | undefined {
  const blank = collectDraftBodyParts(email).filter(
    (p) => p.value !== undefined && p.value.trim() === '',
  );
  if (blank.some((p) => p.showsInHtml)) return 'htmlBody';
  if (blank.some((p) => p.showsInText)) return 'textBody';
  return undefined;
}

export interface AttachmentRemovalPlan {
  /** Parts this call takes off the draft, in stored order. */
  removed: any[];
  /** Parts that stay, in stored order. */
  survivors: any[];
  /**
   * The refusal a bad ref earned, held rather than thrown: resolution runs early, but the
   * body-shape guards and the hash check must still be the first refusal a caller hears.
   */
  error?: PathAccessError;
}

/**
 * Match each removeAttachments ref against the draft's parts, or clear them all.
 *
 * A ref names a blobId (every part with that blob comes off) or, failing that, a unique
 * non-null name. A ref that matches nothing, or a name that matches several, is an error
 * rather than a silent no-op.
 */
export function resolveAttachmentRemovals(
  storedParts: any[],
  refs: string[] | undefined,
  clearAll: boolean,
): AttachmentRemovalPlan {
  if (clearAll) return { removed: storedParts.slice(), survivors: [] };

  let survivors = storedParts.slice();
  const removed: any[] = [];
  for (const ref of refs ?? []) {
    const byBlob = survivors.filter((p) => p.blobId !== ref);
    if (byBlob.length < survivors.length) {
      removed.push(...survivors.filter((p) => p.blobId === ref));
      survivors = byBlob;
      continue;
    }
    // The stored side is trimmed too, because coerceStringArray trims the ref and a MIME
    // filename may legally carry surrounding spaces.
    const nameMatches = survivors.filter((p) => p.name != null && String(p.name).trim() === ref);
    if (nameMatches.length === 1) {
      removed.push(nameMatches[0]);
      survivors = survivors.filter((p) => p !== nameMatches[0]);
      continue;
    }
    if (nameMatches.length > 1) {
      return {
        removed,
        survivors,
        error: new PathAccessError(
          `removeAttachments ref "${describeUntrusted(ref)}" matches ${nameMatches.length} attachments by name; pass the blobId instead (one of: ${joinCapped(survivors.map((p) => p.blobId))}).`,
        ),
      };
    }
    return {
      removed,
      survivors,
      error: new PathAccessError(
        `removeAttachments ref "${describeUntrusted(ref)}" matched no attachment on this draft. Carried blobIds: ${joinCapped(storedParts.map((p) => p.blobId)) || '(none)'}.`,
      ),
    };
  }
  return { removed, survivors };
}

// Re-reference a stored part on the recreated draft. Whitelist exactly these fields: a
// blob-backed part is blobId XOR partId, and `size` is server-set. `demote` turns an
// embedded image whose displaying body is gone into an ordinary attachment; its Content-ID
// rides along, since a Content-ID never makes a part inline on its own.
export function carriedPartFrom(part: any, demote = false): AttachmentPart {
  return {
    blobId: part.blobId,
    type: part.type,
    ...(part.name != null && { name: part.name }),
    ...(demote ? { disposition: 'attachment' } : part.disposition != null && { disposition: part.disposition }),
    ...(part.cid != null && { cid: part.cid }),
  };
}

// The embedded-image references an html body makes, as comparison keys: the same
// references the quote rewriter would act on.
export function htmlCidRefs(html: string | null | undefined): string[] {
  if (!html) return [];
  return sanitizeQuoteHtml(html, { mode: 'collect' }).refs;
}

export function partCid(part: any): string {
  return typeof part?.cid === 'string' ? part.cid : '';
}

export function partBytes(part: any): number {
  return typeof part?.size === 'number' && part.size > 0 ? part.size : 0;
}

export function isImagePart(part: any): boolean {
  return classifyPartType(part?.type).startsWith('image/');
}

// Extract a stored body value by MIME type. A single-format draft has its ONE part
// aliased into BOTH textBody and htmlBody (docs/email-bodies.md), so select by the part's
// actual type, not its list.
//
// THE MATCH IS EXACT ON PURPOSE, unlike the read's rule for a typeless part
// (draftTextBodyType): a typeless part would answer both formats, and the recreate would
// write the text value into the html slot too, silently, even on a metadata-only edit
// (#179).
export function bodyValueForType(parts: any[] | undefined, mimeType: string, bodyValues: Record<string, any>): string | undefined {
  const part = parts?.find((p: any) => p.type === mimeType && p.partId != null && bodyValues[p.partId]);
  return part ? bodyValues[part.partId].value : undefined;
}

// The JMAP body-part shaping for createDraft. Rejects ONLY html that renders to nothing
// and has no image; a draft with neither body gets empty shaping.
export function shapeBodies(textBody?: string, htmlBody?: string) {
  const normalized = normalizeBodies({ textBody, htmlBody });
  if (normalized.htmlOnly && !htmlHasVisibleContent(htmlBody!)) {
    throw new InvalidInputError('This message has no readable body; add text or visible content.');
  }
  return buildBodyParts(normalized);
}
