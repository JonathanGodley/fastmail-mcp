import { locateBodyEdits, NOTE_BODY_EDITS_DISCARDED_TEXT_PART, noteBodyEditsSplitSignature, REJECT_BODY_EDITS_NO_BODY, REJECT_BODY_EDITS_WITHOUT_SIGNATURE, spliceBodyEdits, spliceBodyEditsAt, unmatchedSegments } from './body-edits.js';
import type { BodyEditPart, LocatedBodyEdit } from './body-edits.js';
import { assertBodyInputs, buildBodyParts, htmlHasVisibleContent, isBlank, normalizeBodies } from './body-format.js';
import { bodyHash, classifyPartType, collectDraftBodyParts, hashSavedDraft } from './body-hash.js';
import { buildJoins, insertedBlocks } from './body-joins.js';
import type { InsertedBlock, TokenJoin } from './body-joins.js';
import { expandBodyTokens, scanBodyTokens } from './body-tokens.js';
import type { BodyBlocks, BodyTokenExpansion, BodyTokenScan } from './body-tokens.js';
import { describeUntrusted, InvalidInputError, parseAddress } from './coerce.js';
import { defaultIdentity, identityFor, signatureOf } from './identity.js';
import { buildUnionParts, checkInlineClosure, isRecreatableCid, isReservedCid, reconcileInlineParts } from './inline-images.js';
import type { CidPart, UnionPart } from './inline-images.js';
import { describePartNames, emitInlineNotes, InlineNoteLedger, NOTE_BODY_HASH_DERIVED_PART, noteDiscardedTextPart, noteEmbedMissingAfterSave, noteEmbedUnconfirmed, noteEscapedTokenShips, noteHistoryTokenStored, noteNearMissToken, noteSignatureExpandedInOnePart, noteSignatureTokenStored, noteTokenEmpty, noteUnexpandedSpelling, rejectBrokenDraft, rejectCidCollisionInCall, rejectCidCollisionOnDraft, rejectClearAttachmentsDanglingRefs, rejectDanglingCidRef, rejectExpandSignatureWithoutToken, rejectInterleavedTextParts, rejectMissingBodyHash, rejectRemovalDanglingRef, rejectRepeatedSignatureToken, rejectReservedCidRef, rejectStaleBodyHash, rejectUncarriableBodyPart, rejectUnrecreatableCid } from './inline-notes.js';
import type { AttachmentAvailability } from './inline-notes.js';
import { assertDraftEditValues } from './jmap-draft-edit.js';
import type { SavedBodySizes, UpdateDraftClient, UpdateDraftFields, UpdateDraftOptions, UpdateDraftResult } from './jmap-draft-edit.js';
import { carriedPartFrom, classifyDraftBodyShape, htmlCidRefs, partBytes, partCid, resolveAttachmentRemovals } from './jmap-draft-parts.js';
import type { AttachmentPart } from './jmap-draft-parts.js';
import { EMAIL_BODY_PROPERTIES } from './jmap-email-properties.js';
import { isWildcardIdentityEmail, REJECT_UNVERIFIED_FROM, rejectWildcardFromValue, rejectWildcardIdentityFrom } from './jmap-identities.js';
import type { JmapRequest } from './jmap-protocol.js';
import { isSettableSourceId, SOURCE_ID_HEADER } from './jmap-source-references.js';
import { rejectSignatureEmbeddedImage, signatureBlock, signatureCidRefs } from './reply-quote.js';
import { matchSubjectPrefix, noteEditSubjectPrefix } from './subject-prefix.js';

export async function updateDraft(jmap: UpdateDraftClient, emailId: string, updates: UpdateDraftFields, options: UpdateDraftOptions = {}): Promise<UpdateDraftResult> {
  // Guarded here, unlike the other compose paths, because `updates` IS edit_draft's raw
  // input; createDraft is shared with paths that pass an already-merged body.
  assertBodyInputs(updates);

  const session = await jmap.getSession();

  const getRequest: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/get', {
        accountId: session.accountId,
        ids: [emailId],
        properties: ['id', 'subject', 'from', 'to', 'cc', 'bcc', 'replyTo', 'textBody', 'htmlBody', 'bodyValues', 'mailboxIds', 'keywords', 'inReplyTo', 'references', 'attachments', 'header:X-Forwarded-Message-Id:asMessageIds', SOURCE_ID_HEADER],
        bodyProperties: [...EMAIL_BODY_PROPERTIES],
        fetchTextBodyValues: true,
        fetchHTMLBodyValues: true,
      }, 'getEmail']
    ]
  };

  const getResponse = await jmap.makeRequest(getRequest);
  const existingEmail = jmap.getListResult(getResponse, 0)[0];
  if (!existingEmail) {
    throw new InvalidInputError(`Email with ID "${describeUntrusted(emailId)}" not found`);
  }

  if (!existingEmail.keywords?.$draft) {
    throw new InvalidInputError('Cannot edit a non-draft email');
  }
  jmap.refuseTrashedDraftEdit(existingEmail.mailboxIds, await jmap.getMailboxes());

  const availability: AttachmentAvailability = {
    attachmentsEnabled: options.attachmentsEnabled !== false,
  };

  // The UNION of `attachments` and the media parts routed into the body lists (RFC 8621
  // §4.1.4): reading `attachments` alone would silently drop a body-routed image.
  const storedParts: any[] = buildUnionParts(existingEmail).map((u: UnionPart) => u.part);

  // The recreate rebuilds from flat props. Fastmail assembles the multipart/related
  // embedding from a flat create (live-probed; scripts/probes/foreign-draft-roundtrip.mjs),
  // so embedded images survive it. What flat props cannot spell (a part it cannot
  // re-reference, an interleaved body) is refused loudly rather than mangled (#13, #85).
  const bodyShape = classifyDraftBodyShape(existingEmail);
  if (bodyShape.uncarriablePart) {
    const { part, isMedia } = bodyShape.uncarriablePart;
    throw new InvalidInputError(rejectUncarriableBodyPart(part?.name, part?.type, isMedia));
  }
  if (bodyShape.interleavedTextType) {
    throw new InvalidInputError(rejectInterleavedTextParts());
  }

  const identities = await jmap.getIdentities();
  if (!defaultIdentity(identities)) {
    throw new Error('No sending identities found');
  }

  // Split as createDraft does (#161). `updates.from` stays raw for the non-empty check.
  const parsedUpdateFrom = updates.from ? parseAddress(updates.from) : undefined;

  if (parsedUpdateFrom && isWildcardIdentityEmail(parsedUpdateFrom.email)) {
    throw new InvalidInputError(rejectWildcardFromValue(parsedUpdateFrom.email));
  }

  let selectedIdentity;
  if (updates.from) {
    selectedIdentity = identityFor(identities, parsedUpdateFrom!.email);
    if (!selectedIdentity) {
      throw new InvalidInputError(REJECT_UNVERIFIED_FROM);
    }
  } else {
    const existingFrom = existingEmail.from?.[0]?.email;
    if (existingFrom) {
      selectedIdentity = identityFor(identities, existingFrom) ?? defaultIdentity(identities);
    } else {
      selectedIdentity = defaultIdentity(identities);
    }
  }

  const bodyValues = existingEmail.bodyValues || {};
  const existingTextValue = jmap.bodyValueForType(existingEmail.textBody, 'text/plain', bodyValues);
  const existingHtmlValue = jmap.bodyValueForType(existingEmail.htmlBody, 'text/html', bodyValues);

  assertDraftEditValues(updates);
  const clear = new Set(updates.clearFields ?? []);

  // ---- What this edit does to each body ----
  // Order below: the coupling guards, the hash, the token refusals, then the merge.
  //
  // bodyEdits writes the governing part (the html when the draft has one), and from here on
  // is that part written whole: the spliced result takes every path a handed-back body does.
  const editedPart: BodyEditPart | undefined = updates.bodyEdits
    ? (!isBlank(existingHtmlValue) ? 'htmlBody' : 'textBody')
    : undefined;
  const wroteHtml = updates.htmlBody !== undefined || editedPart === 'htmlBody';
  const wroteText = updates.textBody !== undefined || editedPart === 'textBody';
  const clearedHtml = clear.has('htmlBody');
  const clearedText = clear.has('textBody');
  const wroteAnyBody = wroteText || wroteHtml;
  const clearedAnyBody = clearedText || clearedHtml;
  const touchesBody = wroteAnyBody || clearedAnyBody;

  // ---- The draft's provenance, carried or cleared ----
  // In-Reply-To survives every edit. The forward marking is cleared only through
  // clearFields, on a body edit and a metadata-only edit alike.
  const isReply = !!existingEmail.inReplyTo?.length;
  const carriedForwardHeader: string[] = existingEmail['header:X-Forwarded-Message-Id:asMessageIds'] || [];
  const dropForwardHeader = clear.has('forwardedMessageId');
  // An asAttachment forward is a forward for the marking but not for the noun below. Read
  // off the part UNION: which list holds the .eml is a MIME-shape accident.
  const emlAttached = storedParts.some((p: any) => classifyPartType(p?.type) === 'message/rfc822');
  // The source instance rides with the forward marking: dropped when a FORWARD draft is
  // de-forwarded, kept on a reply draft.
  const storedSourceId = existingEmail[SOURCE_ID_HEADER];
  const trimmedSourceId = typeof storedSourceId === 'string' ? storedSourceId.trim() : undefined;
  const carriedSourceId: string | undefined =
    isSettableSourceId(trimmedSourceId) ? trimmedSourceId : undefined;

  // How the notes name the carried block, from the HEADERS ALONE, never the body's markup.
  const keepNoun = !isReply && carriedForwardHeader.length > 0 && !emlAttached
    ? 'the forwarded block'
    : 'the quote';

  // Holds its refusal (see AttachmentRemovalPlan.error).
  const removalPlan = resolveAttachmentRemovals(
    storedParts,
    updates.removeAttachments,
    clear.has('attachments'),
  );

  // References the STORED body already makes with nothing to supply them; see the check
  // further down.
  const storedPartCids = new Set(storedParts.map(partCid).filter((c) => c !== ''));
  const storedDanglingRefs = htmlCidRefs(existingHtmlValue).filter((r) => !storedPartCids.has(r));

  // ---- The sending identity ----
  // The address this edit writes into `from` (the emailObject build below must use the
  // same value). The sign-off resolves against THAT, not `selectedIdentity`, which may
  // have fallen back to the account default while a stored address is written.
  //
  // Only the THIRD arm writes the identity's own `email`, so only it is refused for a
  // wildcard (#160); a stored `from` is re-written unchanged (see isWildcardIdentityEmail).
  if (!updates.from && !existingEmail.from?.[0]?.email && isWildcardIdentityEmail(selectedIdentity.email)) {
    throw new InvalidInputError(rejectWildcardIdentityFrom(selectedIdentity.email));
  }
  const writtenFromAddress: string | undefined =
    parsedUpdateFrom?.email || existingEmail.from?.[0]?.email || selectedIdentity.email;
  const signingIdentity = writtenFromAddress
    ? identityFor(identities, writtenFromAddress)
    : undefined;
  // The display name written alongside that address: the caller's own in THIS edit's
  // `from` (#161), else the name the stored draft carries against that address, else the
  // signing identity's (#152). Only passed fields change, so a stored name must not be
  // reverted by an edit that never touched `from`. `selectedIdentity.name` is deliberately
  // not a fallback: it would put the default's name before a foreign address.
  // Case-folded rather than matchesIdentity, whose wildcard branch must not apply here.
  const storedFromEmailLower = existingEmail.from?.[0]?.email?.toLowerCase();
  const storedFromName = storedFromEmailLower !== undefined && storedFromEmailLower === writtenFromAddress?.toLowerCase()
    ? existingEmail.from?.[0]?.name
    : undefined;
  // A blank stored name counts as no name, so it cannot beat a real identity name.
  const storedFromNameIfPresent: string | undefined =
    storedFromName && storedFromName.trim() !== '' ? storedFromName : undefined;
  // parseAddress gives no `name` for a blank name half, so it falls through to the stored
  // arm. The documented limit (#161): a stored display name can be REPLACED, never REMOVED.
  const writtenFromName: string | null =
    parsedUpdateFrom?.name ?? storedFromNameIfPresent ?? signingIdentity?.name ?? null;
  const editSignature = signatureOf(signingIdentity);

  // ---- The merge rule, written once and applied twice ----
  // The guards judge the pre-expansion body and the real merge the post-expansion one;
  // one helper keeps the two from drifting. A written body drops the unwritten partner; a
  // no-body edit preserves both; clearFields force the body absent.
  const mergeHtml = (html: string | undefined): string | undefined =>
    clearedHtml ? undefined : (html !== undefined ? html : (wroteAnyBody ? undefined : existingHtmlValue));
  const mergeText = (text: string | undefined): string | undefined =>
    clearedText ? undefined : (text !== undefined ? text : (wroteAnyBody ? undefined : existingTextValue));

  // ---- Body-shape coupling guards ----
  // The text part is a DERIVED fallback when html is present (docs/email-bodies.md).
  //
  // These run AHEAD OF THE HASH CHECK: they name the shape to fix, where a hash failure
  // would send the caller to re-read for a request that is refused anyway.
  if (wroteText && !wroteHtml && !clearedHtml && !isBlank(existingHtmlValue)) {
    throw new InvalidInputError('editing textBody alone won\'t change what most recipients see (they render htmlBody). To change the message, edit htmlBody (the text fallback regenerates automatically); to save a custom plain-text alternative, supply htmlBody alongside it; or use clearFields:[\'htmlBody\'] to make this a plain-text email.');
  }
  // PRE-expansion html on purpose; an html that expands to nothing is refused downstream.
  if (clearedText && !clearedHtml && !isBlank(mergeHtml(updates.htmlBody))) {
    throw new InvalidInputError('textBody can\'t be cleared on its own while htmlBody is present — the text fallback is managed automatically (regenerated from htmlBody, or html-only if none can be derived). Omit textBody from clearFields; or use clearFields:[\'htmlBody\'] to make this a plain-text email.');
  }

  // ---- Proof that the caller's copy of the body is current ----
  // `bodyHash` is a LOST-UPDATE GUARD and nothing else: it proves nothing changed the body
  // since the read or write that issued the hash, never that the caller kept any of it.
  // Recomputed over the same part set `get_email` hashes. The window to the write is
  // accepted; there is no `ifInState` below.
  //
  // Gated on `touchesBody`, not on body-invariance, which the metadata path cannot promise
  // (see the hand-back below).
  if (touchesBody) {
    if (typeof updates.bodyHash !== 'string' || updates.bodyHash.trim() === '') {
      throw new InvalidInputError(rejectMissingBodyHash());
    }
    if (updates.bodyHash.trim() !== bodyHash(collectDraftBodyParts(existingEmail))) {
      throw new InvalidInputError(rejectStaleBodyHash());
    }
  }

  // ---- The parts as the caller authored them ----
  // After the hash check, so a stale caller is told to re-read before any find is judged.
  let authoredHtml = updates.htmlBody;
  let authoredText = updates.textBody;
  let edited: { stored: string; located: LocatedBodyEdit[] } | undefined;
  if (editedPart) {
    const stored = (editedPart === 'htmlBody' ? existingHtmlValue : existingTextValue) ?? '';
    const located = locateBodyEdits(stored, updates.bodyEdits!, editedPart);
    edited = { stored, located };
    const spliced = spliceBodyEdits(stored, located, updates.bodyEdits!.map((op) => op.replace));
    // The guards a whole-body hand-back of the spliced part meets, attributed to bodyEdits,
    // since the offending text may be stored text no op touched.
    try {
      assertBodyInputs({ [editedPart]: spliced });
    } catch (err) {
      if (!(err instanceof InvalidInputError)) throw err;
      throw new InvalidInputError(
        `bodyEdits: the draft's ${editedPart} after these edits fails a body check ` +
        `(an op can escape or remove the offending text): ${err.message}`,
      );
    }
    if (editedPart === 'htmlBody') authoredHtml = spliced;
    else authoredText = spliced;
  }

  // The caller's OWN html, before the `{{signature}}` expansion. Checks that must not see
  // this server's text (an expanded signature may carry a reserved identifier) read this,
  // never workingHtml.
  const callerWrittenHtml = authoredHtml;

  // Replaced only by the expansion below. Never write back into `updates`: an in-process
  // caller can reuse that object across calls.
  let workingHtml = authoredHtml;
  let workingText = authoredText;
  // What each op's replacement stored, which the expansion below can lengthen.
  let storedReplacements = updates.bodyEdits?.map((op) => op.replace);

  // ---- Body tokens ----
  // The ONE thing this tool does to a body it is handed, and it is opt-in.
  //
  // WHY THE TRIGGER IS A FLAG AND NOT THE TOKEN'S PRESENCE: part of a handed-back body was
  // authored by the original's sender, who could plant any in-band trigger. A flag cannot
  // be planted, so a stored `{{signature}}` is stable under every unflagged edit.
  const expandSignature = updates.expandSignature === true;
  const writtenParts: { part: 'textBody' | 'htmlBody'; authored: string; stored?: string }[] = [];
  if (wroteText) writtenParts.push({ part: 'textBody', authored: authoredText!, ...(existingTextValue !== undefined && { stored: existingTextValue }) });
  if (wroteHtml) writtenParts.push({ part: 'htmlBody', authored: authoredHtml!, ...(existingHtmlValue !== undefined && { stored: existingHtmlValue }) });
  const scans = new Map<'textBody' | 'htmlBody', BodyTokenScan>(
    writtenParts.map((p) => [p.part, scanBodyTokens(p.authored)] as const),
  );
  const tokenNotes: string[] = [];
  // The expansion output is the stored part; nothing after it rewrites a written part.
  const joinsByPart = new Map<'textBody' | 'htmlBody', TokenJoin[]>();

  // The `{{signature}}` tokens the flag claims as the caller's own: in a part bodyEdits
  // spliced, only those its replace strings carry, never the untouched stored text.
  const ownSignatures = (part: 'textBody' | 'htmlBody'): number =>
    part === editedPart
      ? updates.bodyEdits!.reduce((n, op) => n + scanBodyTokens(op.replace).counts.signature, 0)
      : scans.get(part)!.counts.signature;

  if (expandSignature) {
    // The only text-keyed refusal on this tool: the flag claims the written part as the
    // caller's own. After the hash check, so a stale caller is told to re-read first.
    const placed = writtenParts.reduce((n, p) => n + ownSignatures(p.part), 0);
    if (placed === 0) {
      throw new InvalidInputError(
        editedPart ? REJECT_BODY_EDITS_WITHOUT_SIGNATURE : rejectExpandSignatureWithoutToken(wroteAnyBody),
      );
    }
    for (const p of writtenParts) {
      const n = ownSignatures(p.part);
      if (n > 1) throw new InvalidInputError(rejectRepeatedSignatureToken(p.part, n));
    }

    // The sign-off's text form depends on whether the MESSAGE ships an html part.
    const messageShipsHtml = !isBlank(mergeHtml(callerWrittenHtml));
    // Which parts a sign-off ACTUALLY landed in (an identity with no signature lands
    // nothing), read after the loop because each part's note is about the other.
    const signatureLanded = new Map<'textBody' | 'htmlBody', boolean>();
    for (const p of writtenParts) {
      const blocks: BodyBlocks = {
        signature: signingIdentity
          ? signatureBlock(editSignature, p.part, messageShipsHtml)
          : { available: false, cause: 'no-identity' },
        // Neither history token expands or is REMOVED here: it is stored text.
        quote: { available: 'as-written' },
        forward: { available: 'as-written' },
      };
      // THE single pass, over the caller's OWN strings: the written part, or each replace
      // of a spliced one. Runs on every written part, because a `\{{signature}}` escape in a
      // flagged call must still be resolved.
      let expansion: Pick<BodyTokenExpansion, 'text' | 'tokens'>;
      let inserted: InsertedBlock[];
      if (p.part === editedPart) {
        const replaced = updates.bodyEdits!.map((op) => expandBodyTokens(op.replace, blocks));
        storedReplacements = replaced.map((r) => r.text);
        const spliced = spliceBodyEditsAt(edited!.stored, edited!.located, storedReplacements);
        expansion = { text: spliced.text, tokens: replaced.flatMap((r) => r.tokens) };
        inserted = replaced.flatMap((r, i) => insertedBlocks(r.tokens, spliced.starts[i]));
      } else {
        expansion = expandBodyTokens(p.authored, blocks);
        inserted = insertedBlocks(expansion.tokens);
      }
      joinsByPart.set(p.part, buildJoins(p.part, expansion.text, inserted));
      if (p.part === 'htmlBody') workingHtml = expansion.text;
      else workingText = expansion.text;
      signatureLanded.set(
        p.part,
        expansion.tokens.some((site) => site.name === 'signature' && site.expanded),
      );
      for (const site of expansion.tokens) {
        if (site.name === 'signature' && !site.expanded && site.cause) {
          tokenNotes.push(noteTokenEmpty('signature', p.part, site.cause));
        }
      }
    }

    // The uneven-sign-off note is owed only when a sign-off ACTUALLY landed.
    for (const p of writtenParts) {
      if (scans.get(p.part)!.counts.signature !== 0 || writtenParts.length <= 1) continue;
      const other = writtenParts.find((q) => q.part !== p.part)!;
      if (!signatureLanded.get(other.part)) continue;
      tokenNotes.push(noteSignatureExpandedInOnePart(other.part, p.part));
    }
  }

  // NOTES, never refusals: the body may be a foreign one handed back, so a refusal keyed on
  // its text could be planted by the original's author and recur on every edit.
  //
  // EVERY TEXT-KEYED NOTE BELOW IS GATED ON A RISE AGAINST THE STORED SCAN (an exact count
  // over the stored bytes), so only what the caller just added is reported. A note added
  // here without the gate is the defect.
  //
  // Every DISTINCT unknown `{{…}}` this call added, as one sentence. DISTINCT is the unit
  // for list and count alike (`describePartNames`' invariant).
  const addedSpellings: string[] = [];

  // A note whose signature takes a part name is per part (counter inside the loop); the
  // escape, near-miss and history notes take only the text, so they dedupe ACROSS the edit.
  // The count-rise budgets stay per part, because the stored bytes are per part.

  const reportedEscapes = new Set<string>();
  const namedMisses = new Set<string>();
  const notedHistory = new Set<string>();

  for (const p of writtenParts) {
    const scan = scans.get(p.part)!;
    const storedScan = scanBodyTokens(p.stored ?? '');

    // Flagged and unflagged alike: an unknown spelling ships either way.
    const storedSpellings = new Map<string, number>();
    for (const s of storedScan.otherSpellings) {
      storedSpellings.set(s.text, (storedSpellings.get(s.text) ?? 0) + 1);
    }
    for (const s of scan.otherSpellings) {
      const budget = storedSpellings.get(s.text) ?? 0;
      if (budget > 0) { storedSpellings.set(s.text, budget - 1); continue; }
      if (!addedSpellings.includes(s.text)) addedSpellings.push(s.text);
    }

    if (!expandSignature) {
      const added = scan.counts.signature - storedScan.counts.signature;
      if (added > 0) tokenNotes.push(noteSignatureTokenStored(p.part, added));
      const storedEscapes = new Map<string, number>();
      for (const e of storedScan.escapes) storedEscapes.set(e.text, (storedEscapes.get(e.text) ?? 0) + 1);
      for (const e of scan.escapes) {
        const budget = storedEscapes.get(e.text) ?? 0;
        if (budget > 0) { storedEscapes.set(e.text, budget - 1); continue; }
        if (reportedEscapes.has(e.text)) continue;
        reportedEscapes.add(e.text);
        tokenNotes.push(noteEscapedTokenShips(e.text));
      }
    } else if (p.part === editedPart) {
      // A token formed where a replace meets the text beside it is in no string the flag
      // expands, so it ships literally. Stored tokens are counted only where no op matched,
      // or one an op deletes would cancel it out.
      const untouched = unmatchedSegments(edited!.stored, edited!.located)
        .reduce((n, s) => n + scanBodyTokens(s).counts.signature, 0);
      const surplus = scan.counts.signature - untouched - ownSignatures(p.part);
      if (surplus > 0) tokenNotes.push(noteBodyEditsSplitSignature(editedPart, surplus));
    }
    // Count rise per token, the signature note's gate: a `{{quote}}` sitting in the quoted
    // history is the original author's text and rides along on every edit.
    const history = (['quote', 'forward'] as const)
      .filter((t) => scan.counts[t] - storedScan.counts[t] > 0)
      .filter((t) => !notedHistory.has(t));
    for (const t of history) notedHistory.add(t);
    if (history.length > 0) tokenNotes.push(noteHistoryTokenStored([...history]));

    // Per-text budget, the escape note's gate rather than the count one, because a
    // near-miss is reported BY ITS LITERAL TEXT and two different spellings must not
    // cancel each other out.
    const storedMisses = new Map<string, number>();
    for (const m of storedScan.nearMisses) storedMisses.set(m.text, (storedMisses.get(m.text) ?? 0) + 1);
    for (const miss of scan.nearMisses) {
      const budget = storedMisses.get(miss.text) ?? 0;
      if (budget > 0) { storedMisses.set(miss.text, budget - 1); continue; }
      if (namedMisses.has(miss.text)) continue;
      namedMisses.add(miss.text);
      tokenNotes.push(noteNearMissToken(miss.text, miss.name));
    }
  }

  if (addedSpellings.length > 0) {
    tokenNotes.push(
      noteUnexpandedSpelling(describePartNames(addedSpellings), addedSpellings.length),
    );
  }

  // An html-alone edit drops a stored text part that may have been hand-written; say so.
  if (wroteHtml && !wroteText && !clearedText && !isBlank(existingTextValue)) {
    tokenNotes.push(editedPart ? NOTE_BODY_EDITS_DISCARDED_TEXT_PART : noteDiscardedTextPart());
  }

  // A reply or forward prefix edited ONTO a draft that cannot thread (#188), with the
  // matcher compose uses.
  //
  // THE TRIGGER IS `updates.subject`, never the merged value, or every later body edit of
  // a prefixed draft would repeat the warning.
  //
  // ALL THREE stored markers count as earning the prefix: References alone threads, and a
  // forward carries only the forwarded id.
  const storedThreadMarkers =
    (existingEmail.inReplyTo?.length ?? 0) > 0
    || (existingEmail.references?.length ?? 0) > 0
    || (existingEmail['header:X-Forwarded-Message-Id:asMessageIds']?.length ?? 0) > 0;
  const prefixTyped = storedThreadMarkers ? undefined : matchSubjectPrefix(updates.subject);

  const mergedSubject = clear.has('subject') ? '' : (updates.subject !== undefined ? updates.subject : (existingEmail.subject || ''));
  const mergedTo      = clear.has('to')      ? [] : (updates.to      !== undefined ? updates.to.map(parseAddress)      : (existingEmail.to || []));
  const mergedCc      = clear.has('cc')      ? [] : (updates.cc      !== undefined ? updates.cc.map(parseAddress)      : (existingEmail.cc || []));
  const mergedBcc     = clear.has('bcc')     ? [] : (updates.bcc     !== undefined ? updates.bcc.map(parseAddress)     : (existingEmail.bcc || []));
  const mergedReplyTo = clear.has('replyTo') ? [] : (updates.replyTo !== undefined ? updates.replyTo.map(parseAddress) : (existingEmail.replyTo || null));

  // ---- The bodies that ship ----
  const mergedTextRaw = mergeText(workingText);
  const mergedHtmlRaw = mergeHtml(workingHtml);

  // ONLY when a body was written: a metadata-only edit must NOT inject a text part into an
  // html-only draft.
  let textBodyValue = mergedTextRaw;
  let htmlBodyValue = mergedHtmlRaw;
  if (wroteAnyBody) {
    const normalized = normalizeBodies({ textBody: mergedTextRaw, htmlBody: mergedHtmlRaw });
    textBodyValue = normalized.textBody;
    htmlBodyValue = normalized.htmlBody;
    if (normalized.htmlOnly && !htmlHasVisibleContent(mergedHtmlRaw!)) {
      throw new InvalidInputError('This message has no readable body; add text or visible content.');
    }
  }

  // Reject a body-less RESULT only when this edit touched the body: a metadata-only edit
  // may run against a draft with no body yet. `touchesBody`, not `wroteAnyBody`, so
  // clearing the last body is caught.
  if (touchesBody && isBlank(textBodyValue) && isBlank(htmlBodyValue)) {
    throw new InvalidInputError(editedPart
      ? REJECT_BODY_EDITS_NO_BODY
      : 'a draft needs a body; supply textBody or htmlBody (this edit would leave it with neither).');
  }

  // ---- Part assembly: apply the removals resolved earlier, work out what the surviving
  // parts still do for the body that actually ships, then append (#13) ----

  // Raised HERE so a body-shape error keeps precedence over an attachment one.
  if (removalPlan.error) throw removalPlan.error;

  const finalHtmlRefs = htmlCidRefs(htmlBodyValue);

  // A stored Content-ID this server cannot reproduce is refused rather than mangled. AFTER
  // the removals, so removing the offending part is not blocked, and only on a body edit:
  // the carry copies such a value verbatim, so other edits are safe and are the repair.
  if (touchesBody) {
    for (const part of removalPlan.survivors) {
      const cid = partCid(part);
      if (cid && !isRecreatableCid(cid)) throw new InvalidInputError(rejectUnrecreatableCid(cid));
    }
  }

  // What becomes of each surviving part now the shipping body is known (see
  // reconcileInlineParts). A part no longer displayed that is someone else's is demoted,
  // never dropped: those bytes are not this server's to discard. Body edits only.
  const reconciled = touchesBody
    ? reconcileInlineParts({
        storedParts: removalPlan.survivors as CidPart[],
        referencedCids: finalHtmlRefs,
        htmlShips: !isBlank(htmlBodyValue),
      })
    : null;

  const ledger = new InlineNoteLedger();
  const carriedParts: AttachmentPart[] = [];
  if (reconciled) {
    reconciled.parts.forEach(({ part, action }, index) => {
      // Keyed by POSITION, not by blob: two parts can share a blobId, and the ledger
      // replaces by key.
      const key = `part:${index}`;
      if (action === 'removed') {
        ledger.record({ key, outcome: 'removed', name: (part as any).name });
        return;
      }
      if (action === 'degraded') {
        ledger.record({ key, outcome: 'degraded', name: (part as any).name });
      }
      carriedParts.push(carriedPartFrom(part, action === 'degraded'));
    });
  } else {
    for (const part of removalPlan.survivors) carriedParts.push(carriedPartFrom(part));
  }

  // What survived, then the caller's own additions. This method mints no parts.
  let finalAttachments: AttachmentPart[] = carriedParts.slice();
  if (updates.attachments?.length) {
    // Marked inline exactly when the shipping body references it, which is only knowable
    // here (the upload cannot see the body the edit ends up with).
    const displays = (p: AttachmentPart) =>
      !isBlank(htmlBodyValue) && partCid(p) !== '' && finalHtmlRefs.includes(partCid(p));
    finalAttachments = finalAttachments.concat(
      updates.attachments.map((p, index) => {
        if (displays(p)) return { ...p, disposition: 'inline' };
        // A Content-ID the body does not display: kept, and reported. Keyed by position so
        // it cannot collide with a displayed file's identifier-keyed record.
        if (partCid(p) !== '') {
          ledger.record({ key: `supplied:${index}`, outcome: 'degraded', name: p.name });
        }
        return p;
      }),
    );
  }

  // ---- Checks over the assembled state, in the order a caller can act on ----

  const finalPartCids = new Set(
    finalAttachments.map((p) => (typeof p.cid === 'string' ? p.cid : '')).filter((c) => c !== ''),
  );
  const danglingRefs = finalHtmlRefs.filter((r) => !finalPartCids.has(r));

  // A reference left dangling BY THIS CALL'S REMOVAL: a diff, so a pre-existing break is
  // not attributed to it.
  const removedCids = new Set(removalPlan.removed.map(partCid).filter((c) => c !== ''));
  const removalCaused = danglingRefs.filter((r) => removedCids.has(r));
  if (removalCaused.length > 0) {
    throw new InvalidInputError(
      clear.has('attachments')
        ? rejectClearAttachmentsDanglingRefs()
        : rejectRemovalDanglingRef(removalCaused[0]),
    );
  }

  if (touchesBody) {
    // The stored body was already broken; this wording wins, since recreating the draft is
    // the repair either way. POST-MERGE, so an edit that fixes the references passes.
    const stillBroken = danglingRefs.filter((r) => storedDanglingRefs.includes(r));
    if (stillBroken.length > 0) throw new InvalidInputError(rejectBrokenDraft(stillBroken, availability));

    // A reserved identifier naming NO part this draft carries: the caller minted it, and no
    // later call can supply it. One that resolves is a handed-back embed and is fine.
    for (const ref of htmlCidRefs(callerWrittenHtml)) {
      if (isReservedCid(ref) && !finalPartCids.has(ref)) {
        throw new InvalidInputError(rejectReservedCidRef(ref));
      }
    }

    if (danglingRefs.length > 0) {
      // One the caller did not write came in with an expanded sign-off.
      const fromSignature = expandSignature
        && signatureCidRefs(editSignature).includes(danglingRefs[0])
        && !htmlCidRefs(callerWrittenHtml).includes(danglingRefs[0]);
      throw new InvalidInputError(fromSignature
        ? rejectSignatureEmbeddedImage(danglingRefs[0])
        : rejectDanglingCidRef(danglingRefs[0], availability));
    }
  }

  // Two parts sharing one identifier make every reference to it ambiguous.
  const appendedCids = (updates.attachments ?? [])
    .map((p) => (typeof p.cid === 'string' ? p.cid : ''))
    .filter((c) => c !== '');
  const appendedCidCounts = new Map<string, number>();
  for (const cid of appendedCids) appendedCidCounts.set(cid, (appendedCidCounts.get(cid) ?? 0) + 1);
  for (const [cid, n] of appendedCidCounts) {
    if (n > 1) throw new InvalidInputError(rejectCidCollisionInCall(n, cid));
  }
  const carriedCids = new Set(carriedParts.map((p) => p.cid ?? '').filter((c) => c !== ''));
  for (const cid of appendedCidCounts.keys()) {
    if (carriedCids.has(cid)) throw new InvalidInputError(rejectCidCollisionOnDraft(cid));
  }

  // Self-check, not a caller-facing rule. This method mints nothing, hence the empty list.
  checkInlineClosure({
    htmlBodies: touchesBody ? [htmlBodyValue] : [],
    finalPartCids: finalAttachments.map((p) => p.cid),
    attachedMintedCids: [],
    skip: !touchesBody,
  });

  // What the shipping body displays, keyed by identifier. Reported only when this call
  // could have CHANGED it, or every subject edit would repeat it.
  //
  // The basis is REFERENCE MEMBERSHIP, not stored disposition: a stored plain attachment
  // the edited body starts referencing is displayed. Compose reads the disposition, which
  // agrees there because it dispositions every part itself.
  const reportsEmbeds = touchesBody || !!updates.attachments?.length;
  const bytesByCid = new Map<string, number>();
  for (const part of storedParts) {
    if (partCid(part)) bytesByCid.set(partCid(part), partBytes(part));
  }
  const embeddedNow = reportsEmbeds
    ? finalAttachments.filter(
        (p) => typeof p.cid === 'string' && p.cid !== '' && finalHtmlRefs.includes(p.cid),
      )
    : [];

  const emailObject: any = {
    mailboxIds: existingEmail.mailboxIds,
    keywords: { ...(existingEmail.keywords || {}), $draft: true },
    from: [{ name: writtenFromName, email: writtenFromAddress }],
    to: mergedTo,
    cc: mergedCc,
    bcc: mergedBcc,
    subject: mergedSubject,
    ...(mergedReplyTo?.length && { replyTo: mergedReplyTo }),
    ...(existingEmail.inReplyTo && { inReplyTo: existingEmail.inReplyTo }),
    ...(existingEmail.references && { references: existingEmail.references }),
    // A foreign value failing Fastmail's header-SET validation fails the CREATE loudly with
    // the old draft intact; clearing the marking is the repair.
    ...(carriedForwardHeader.length > 0 && !dropForwardHeader && { 'header:X-Forwarded-Message-Id:asMessageIds': carriedForwardHeader }),
    ...(carriedSourceId !== undefined && !(dropForwardHeader && !isReply) && { [SOURCE_ID_HEADER]: carriedSourceId }),
    ...(finalAttachments.length && { attachments: finalAttachments }),
  };

  Object.assign(emailObject, buildBodyParts({ textBody: textBodyValue, htmlBody: htmlBodyValue }));

  // The text size is the one thing about the saved draft the caller cannot work out when
  // this edit derived that part from the html.
  const savedBodies: SavedBodySizes | undefined = touchesBody
    ? {
        ...(!isBlank(htmlBodyValue) && { htmlBodySize: htmlBodyValue!.length }),
        ...(!isBlank(textBodyValue) && { textBodySize: textBodyValue!.length }),
        ...(wroteHtml && !wroteText && !isBlank(textBodyValue) && { textDerived: true as const }),
      }
    : undefined;

  // Create-then-dispose, NOT one combined Email/set. Fastmail silently no-ops an in-place
  // body update, so a recreate is mandatory, and RFC 8620 §6.3 does not make create and
  // destroy atomic: a server MAY destroy even when the create fails. Worst case here is a
  // duplicate, never a vanished draft. Do NOT "optimize" this into one call.
  const createRequest: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/set', {
        accountId: session.accountId,
        create: { draft: emailObject },
      }, 'createDraft']
    ]
  };

  const createResponse = await jmap.makeRequest(createRequest);
  const createResult = jmap.getMethodResult(createResponse, 0);

  if (createResult.notCreated?.draft) {
    jmap.throwSingleSetError(createResult.notCreated.draft, 'create updated draft');
  }

  const newEmailId = createResult.created?.draft?.id;
  if (!newEmailId) {
    throw new Error('Draft update returned no email ID');
  }

  // The edit has SUCCEEDED. The old copy is DESTROYED, not trashed, as Fastmail's own client
  // does on a draft save (#229); bodyHash is the guard against a stale-copy overwrite.
  //
  // A destroy the server does not confirm leaves a duplicate with the OLD content: reported
  // as an orphan, NOT thrown, since the edit succeeded. `notFound` is its own outcome: the
  // old copy went during this edit, which is what another client saving the draft looks like.
  let destroyedOldDraftId: string | undefined;
  let vanishedOldDraftId: string | undefined;
  let orphanedOldDraftId: string | undefined;
  let orphanedOldDraftReason: string | undefined;
  try {
    const destroyResponse = await jmap.makeRequest({
      using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
      methodCalls: [
        ['Email/set', {
          accountId: session.accountId,
          destroy: [emailId],
        }, 'destroyOldDraft']
      ]
    });
    // Confirm POSITIVELY from `destroyed`: absence from both lists means the server said
    // nothing.
    const destroyResult = jmap.getMethodResult(destroyResponse, 0);
    const destroySetError = jmap.setErrorFor(destroyResult.notDestroyed, emailId);
    if (destroySetError?.type === 'notFound') {
      vanishedOldDraftId = emailId;
    } else if (destroySetError) {
      orphanedOldDraftId = emailId;
      orphanedOldDraftReason = jmap.describeSetError(destroySetError);
    } else if (Array.isArray(destroyResult.destroyed) && destroyResult.destroyed.includes(emailId)) {
      destroyedOldDraftId = emailId;
    } else {
      orphanedOldDraftId = emailId;
      orphanedOldDraftReason = 'the server did not report the delete as applied';
    }
  } catch (err) {
    orphanedOldDraftId = emailId;
    orphanedOldDraftReason = err instanceof Error ? err.message : String(err);
  }

  // Confirm what the saved draft carries, ONLY when this call attached an embedded image,
  // the one outcome the result would otherwise assert without evidence. Nothing here may
  // fail the edit, which has already succeeded.
  const followUpNotes: string[] = [];
  const attachedInlineCids = embeddedNow
    .map((p) => p.cid as string)
    .filter((cid) => appendedCidCounts.has(cid));
  if (attachedInlineCids.length > 0) {
    try {
      const savedParts = await jmap.readDraftParts(newEmailId);
      const savedByCid = new Map<string, any>();
      for (const part of savedParts) {
        if (partCid(part)) savedByCid.set(partCid(part), part);
      }
      const missing = attachedInlineCids.filter((cid) => !savedByCid.has(cid));
      if (missing.length > 0) followUpNotes.push(noteEmbedMissingAfterSave(missing.length));
      for (const [cid, part] of savedByCid) {
        if (partBytes(part) > 0) bytesByCid.set(cid, partBytes(part));
      }
    } catch {
      followUpNotes.push(noteEmbedUnconfirmed());
    }
  }

  for (const part of embeddedNow) {
    const cid = part.cid as string;
    ledger.record({
      key: `cid:${cid}`,
      outcome: 'embedded',
      bytes: bytesByCid.get(cid) ?? 0,
      name: part.name,
      isImage: true,
    });
  }

  // ---- The hash the caller's NEXT edit will need ----
  // Issued only where the saved draft's governing part (the html when one ships, else the
  // text) is one the caller supplied or already held. A `{{signature}}` expanded into it
  // does not change that: the join lines show where the block landed.
  //
  //  - A metadata-only edit issues none. It COPIES the bodies, so a held hash usually stays
  //    good, but that is a property of the DRAFT: a typeless body part is not carried (see
  //    `draftInterleavedTextType` in body-hash.ts), and re-filing an image out of a body list
  //    changes the hashed part set.
  //  - A governing part this server DERIVED during this call (e.g. a text fallback from new
  //    html): withheld, because the caller does not hold its bytes and could not write a
  //    bodyEdits find against it. The test is whether the caller holds the bytes, not
  //    authorship: clearing htmlBody on a draft that never had one leaves stored text the
  //    caller already held, so that edit issues a hash.
  //
  // Otherwise it comes from `hashSavedDraft`, which states the provenance rule.
  const governingSupplied = !isBlank(htmlBodyValue)
    ? wroteHtml
    : wroteText || (isBlank(existingHtmlValue) && textBodyValue === existingTextValue);
  let issuedBodyHash: string | undefined;
  let bodyHashWithheld: string | undefined;
  if (touchesBody) {
    if (!governingSupplied) {
      bodyHashWithheld = NOTE_BODY_HASH_DERIVED_PART;
    } else {
      const outcome = await hashSavedDraft(newEmailId, (id) => jmap.readDraftBody(id));
      if ('bodyHash' in outcome) issuedBodyHash = outcome.bodyHash;
      else bodyHashWithheld = outcome.bodyHashWithheld;
    }
  }

  const tally = ledger.tally();
  const notes = [
    ...emitInlineNotes(tally, { surface: 'draft', keepNoun }),
    ...tokenNotes,
    ...followUpNotes,
    ...(prefixTyped ? [noteEditSubjectPrefix(prefixTyped)] : []),
  ];
  const touchedInlineImages = tally.embedded > 0 || tally.degraded > 0 || tally.removed > 0;
  const joins = [...(joinsByPart.get('htmlBody') ?? []), ...(joinsByPart.get('textBody') ?? [])];

  return {
    id: newEmailId,
    ...(savedBodies && { savedBodies }),
    ...(destroyedOldDraftId && { destroyedOldDraftId }),
    ...(vanishedOldDraftId && { vanishedOldDraftId }),
    ...(orphanedOldDraftId && { orphanedOldDraftId, orphanedOldDraftReason }),
    ...(issuedBodyHash !== undefined && { bodyHash: issuedBodyHash }),
    ...(bodyHashWithheld !== undefined && { bodyHashWithheld }),
    ...(touchedInlineImages && {
      inlineImages: { embedded: tally.embedded, degraded: tally.degraded, removed: tally.removed },
    }),
    ...(editedPart && {
      bodyEdits: {
        part: editedPart,
        ops: edited!.located.map((op, i) => ({ ...op, replacementSize: storedReplacements![i].length })),
      },
    }),
    ...(joins.length > 0 && { joins }),
    ...(notes.length > 0 && { notes }),
  };
}
