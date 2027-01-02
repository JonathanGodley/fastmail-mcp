import { isBlank } from './body-format.js';
import { InvalidInputError, parseAddress } from './coerce.js';
import { defaultIdentity, identityFor } from './identity.js';
import type { JmapClientMembers } from './jmap-client-members.js';
import type { AttachmentPart } from './jmap-draft-parts.js';
import { isWildcardIdentityEmail, REJECT_UNVERIFIED_FROM, rejectWildcardFromValue, rejectWildcardIdentityFrom } from './jmap-identities.js';
import { resolveMailbox } from './jmap-mailbox-resolve.js';
import type { JmapRequest } from './jmap-protocol.js';
import { isSettableSourceId, SOURCE_ID_HEADER } from './jmap-source-references.js';

export type CreateDraftClient = Pick<JmapClientMembers,
  'getSession' | 'getIdentities' | 'getMailboxes' | 'findByExactRole' | 'shapeBodies' | 'makeRequest'
  | 'getMethodResult' | 'throwSingleSetError'
>;

export interface NewDraftFields {
  to?: string[];
  cc?: string[];
  bcc?: string[];
  subject?: string;
  textBody?: string;
  htmlBody?: string;
  from?: string;
  mailbox?: string;
  inReplyTo?: string[];
  references?: string[];
  replyTo?: string[];
  forwardedMessageId?: string[];
  sourceEmailId?: string;
  attachments?: AttachmentPart[];
}

export async function createDraft(jmap: CreateDraftClient, email: NewDraftFields): Promise<string> {
  const session = await jmap.getSession();

  // At least one meaningful field; blank bodies count as absent, attachments as content.
  if (!email.to?.length && !email.subject && isBlank(email.textBody) && isBlank(email.htmlBody) && !email.attachments?.length) {
    throw new InvalidInputError('At least one of to, subject, textBody, htmlBody, or attachments must be provided');
  }

  const identities = await jmap.getIdentities();
  if (!defaultIdentity(identities)) {
    throw new Error('No sending identities found');
  }

  // `from` takes "Name <address>" (#161) and is split BEFORE anything looks at it:
  // matchesIdentity takes a bare addr-spec only (do not widen it). The name half is never
  // validated, because nothing on the platform reads it.
  const parsedFrom = email.from ? parseAddress(email.from) : undefined;

  // Before the identity match; see isWildcardIdentityEmail.
  if (parsedFrom && isWildcardIdentityEmail(parsedFrom.email)) {
    throw new InvalidInputError(rejectWildcardFromValue(parsedFrom.email));
  }

  let selectedIdentity;
  if (email.from) {
    selectedIdentity = identityFor(identities, parsedFrom!.email);
    if (!selectedIdentity) {
      throw new InvalidInputError(REJECT_UNVERIFIED_FROM);
    }
  } else {
    selectedIdentity = defaultIdentity(identities);
  }

  // With no `from`, the identity's OWN `email` is written, which for a wildcard is the
  // pattern (#160).
  if (!email.from && isWildcardIdentityEmail(selectedIdentity.email)) {
    throw new InvalidInputError(rejectWildcardIdentityFrom(selectedIdentity.email));
  }

  const fromEmail = parsedFrom?.email || selectedIdentity.email;
  // The caller's own display name if given, else the verifying identity's.
  const fromName = parsedFrom?.name ?? selectedIdentity.name;

  const mailboxes = await jmap.getMailboxes();
  let draftMailboxId: string;
  if (email.mailbox) {
    draftMailboxId = resolveMailbox(mailboxes, email.mailbox).id;
  } else {
    // EXACT role, the same question sendDraft's gate asks, or this would produce a draft
    // the send can never accept. Never a name substring.
    const draftsMailbox = jmap.findByExactRole(mailboxes, 'drafts');
    if (!draftsMailbox) {
      throw new Error(
        'Could not find a Drafts mailbox (no mailbox in this account carries the "drafts" role). ' +
        'Pass the mailbox parameter to save this draft somewhere explicitly — but note that ' +
        'send_draft only sends a draft that is in the Drafts folder.',
      );
    }
    draftMailboxId = draftsMailbox.id;
  }

  const mailboxIds: Record<string, boolean> = {};
  mailboxIds[draftMailboxId] = true;

  const emailObject: any = {
    mailboxIds,
    keywords: { $draft: true },
    from: [{ name: fromName, email: fromEmail }],
  };

  if (email.to?.length) emailObject.to = email.to.map(parseAddress);
  if (email.cc?.length) emailObject.cc = email.cc.map(parseAddress);
  if (email.bcc?.length) emailObject.bcc = email.bcc.map(parseAddress);
  if (email.subject) emailObject.subject = email.subject;
  if (email.inReplyTo?.length) emailObject.inReplyTo = email.inReplyTo;
  if (email.references?.length) emailObject.references = email.references;
  if (email.replyTo?.length) emailObject.replyTo = email.replyTo.map(parseAddress);
  // A header SET, round-tripped by Fastmail, which rejects CRLF/non-ASCII. draft_email vets it;
  // edit_draft carries the stored value unvetted (see isSettableMessageId).
  if (email.forwardedMessageId?.length) emailObject['header:X-Forwarded-Message-Id:asMessageIds'] = email.forwardedMessageId;
  // Vetted at this single seam, so a malformed value degrades to absent rather than
  // failing the create.
  if (isSettableSourceId(email.sourceEmailId)) emailObject[SOURCE_ID_HEADER] = email.sourceEmailId;
  if (email.attachments?.length) emailObject.attachments = email.attachments;
  Object.assign(emailObject, jmap.shapeBodies(email.textBody, email.htmlBody));

  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/set', {
        accountId: session.accountId,
        create: { draft: emailObject }
      }, 'createDraft']
    ]
  };

  const response = await jmap.makeRequest(request);

  const result = jmap.getMethodResult(response, 0);

  if (result.notCreated?.draft) {
    jmap.throwSingleSetError(result.notCreated.draft, 'create draft');
  }

  const emailId = result.created?.draft?.id;
  if (!emailId) {
    throw new Error('Draft creation returned no email ID');
  }

  return emailId;
}
