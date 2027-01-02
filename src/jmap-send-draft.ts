import { describeUntrusted, InvalidInputError, joinCapped } from './coerce.js';
import { identityFor } from './identity.js';
import { buildUnionParts } from './inline-images.js';
import type { UnionPart } from './inline-images.js';
import { noteSentWithEmbedded } from './inline-notes.js';
import type { JmapClientMembers } from './jmap-client-members.js';
import { findBlankBodyPart, isImagePart, partBytes } from './jmap-draft-parts.js';
import { isWildcardIdentityEmail } from './jmap-identities.js';
import type { JmapRequest } from './jmap-protocol.js';
import { isPlainResponseMap } from './jmap-set-results.js';
import { readSourceReferences, SOURCE_ID_HEADER } from './jmap-source-references.js';
import type { SourceReferences } from './jmap-source-references.js';

export type SendDraftClient = Pick<JmapClientMembers,
  'getSession' | 'makeRequest' | 'getListResult' | 'getIdentities' | 'getMailboxes' | 'findByExactRole'
  | 'getMethodResult' | 'throwSingleSetError'
>;

// What sendDraft returns, read off the same pre-send Email/get that validates the draft.
export interface SendDraftOutcome {
  submissionId: string;
  sourceReferences: SourceReferences;
  // What the transmitted message actually carried as embedded images (#13).
  notes?: string[];
}

export async function sendDraft(jmap: SendDraftClient, emailId: string): Promise<SendDraftOutcome> {
  const session = await jmap.getSession();

  // The provenance headers ride on this read: the draft is submitted by reference, so
  // they cannot change during submission.
  const getRequest: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
    methodCalls: [
      ['Email/get', {
        accountId: session.accountId,
        ids: [emailId],
        properties: [
          'id', 'from', 'to', 'cc', 'bcc', 'replyTo', 'keywords', 'mailboxIds',
          'textBody', 'htmlBody', 'bodyValues',
          'attachments',
          'inReplyTo', 'header:X-Forwarded-Message-Id:asMessageIds', SOURCE_ID_HEADER,
        ],
        // `attachments` and disposition/cid/name are for the RECEIPT ONLY; they vet nothing.
        bodyProperties: ['partId', 'blobId', 'type', 'size', 'disposition', 'cid', 'name'],
        fetchTextBodyValues: true,
        fetchHTMLBodyValues: true,
      }, 'getEmail']
    ]
  };

  const getResponse = await jmap.makeRequest(getRequest);
  const email = jmap.getListResult(getResponse, 0)[0];
  if (!email) {
    throw new InvalidInputError(`Email with ID "${describeUntrusted(emailId)}" not found`);
  }

  if (!email.keywords?.$draft) {
    throw new InvalidInputError('Cannot send a non-draft email');
  }

  // Reject an empty body part before an irreversible send: another client's draft can carry
  // one. Reject rather than sanitise, since stripping it means a recreate; edit_draft is the
  // fix path.
  const blankPart = findBlankBodyPart(email);
  if (blankPart === 'htmlBody') {
    throw new InvalidInputError('This draft has an empty htmlBody that would render blank to recipients. Edit the draft to supply or clear htmlBody before sending.');
  }
  if (blankPart === 'textBody') {
    throw new InvalidInputError('This draft has an empty textBody that would render blank for plain-text recipients. Edit the draft to supply or clear textBody before sending.');
  }

  const allRecipients: { email: string }[] = [
    ...(email.to || []),
    ...(email.cc || []),
    ...(email.bcc || []),
  ];

  if (allRecipients.length === 0) {
    throw new InvalidInputError('Draft has no recipients. Edit the draft to add a to/cc/bcc recipient before sending.');
  }

  const fromEmail = email.from?.[0]?.email;
  if (!fromEmail) {
    throw new InvalidInputError('Draft has no from address. Edit the draft to set a from address before sending.');
  }

  // A stored wildcard PATTERN never goes on the wire (#160). The ONLY check a stored
  // pattern meets (see isWildcardIdentityEmail); the identity check below would pass it.
  if (isWildcardIdentityEmail(fromEmail)) {
    throw new InvalidInputError(
      `This draft's from address is the wildcard pattern "${describeUntrusted(fromEmail)}", not an address. ` +
      'Edit the draft with an explicit from before sending.',
    );
  }

  const identities = await jmap.getIdentities();
  const selectedIdentity = identityFor(identities, fromEmail);
  if (!selectedIdentity) {
    throw new InvalidInputError('From address on draft does not match any sending identity. Edit the draft to set a from address matching one of your verified identities before sending.');
  }

  // One mailbox fetch serves both the Drafts gate below and the Sent target further down.
  const mailboxes = await jmap.getMailboxes();

  // A DRAFT IS SENDABLE ONLY FROM THE DRAFTS FOLDER: filed anywhere else, someone has made
  // it something other than outbound mail. MEMBERSHIP, NOT EXCLUSIVITY: a label beside
  // Drafts is not a move.
  //
  // EXACT role, never a name substring, which in front of an irreversible send would
  // PERMIT a "Draft notes" folder. Both arms refuse: no drafts-role mailbox is not a permit.
  const draftsMailbox = jmap.findByExactRole(mailboxes, 'drafts');
  if (!draftsMailbox) {
    throw new Error(
      'Could not find a Drafts mailbox (no mailbox in this account carries the "drafts" role), ' +
      'so this draft cannot be confirmed to be in Drafts. send_draft only sends a draft that is ' +
      'in the Drafts folder.',
    );
  }
  // Read like the client's other mailboxIds reads (see setErrorFor): hasOwnProperty, or
  // "constructor" OPENS the gate; the VALUE must be `true`, not merely present; and
  // isPlainResponseMap. Nothing on Fastmail produces these shapes, but this check stands in
  // front of the only irreversible action here.
  //
  // AN UNREADABLE MAP GETS ITS OWN REFUSAL rather than `{}`, which would hand back a
  // move_email repair for a draft that may already be in Drafts.
  const filing = email.mailboxIds;
  if (!isPlainResponseMap(filing)) {
    throw new Error(
      'The server returned this draft with no readable mailboxIds, so this server cannot ' +
      'tell whether it is in the Drafts folder and will not send it. Nothing was sent. ' +
      'This is a fault in the response rather than in the call, and no tool here can ' +
      'repair it: report it rather than retrying.',
    );
  }
  const inMailbox = (id: string) =>
    Object.prototype.hasOwnProperty.call(filing, id) && filing[id] === true;

  if (!inMailbox(draftsMailbox.id)) {
    const filedIn = Object.keys(filing)
      .filter(id => filing[id] === true)
      .map(id => {
        const mailbox = mailboxes.find(mb => mb?.id === id);
        const name = describeUntrusted(mailbox?.name);
        if (mailbox && name.trim() !== '') return `"${name}"`;
        return `${mailbox ? 'unnamed' : 'unknown'} mailbox (id: "${describeUntrusted(id)}")`;
      });
    throw new InvalidInputError(
      'This draft is not in the Drafts folder, so it will not be sent' +
      (filedIn.length > 0 ? ` (it is in: ${joinCapped(filedIn)})` : '') +
      '. Move it back to Drafts with move_email and send it again.',
    );
  }

  // EXACT role, as for Drafts: a name substring would file the sent copy into
  // "Presentations". Refused BEFORE the submission, so nothing is transmitted.
  const sentMailbox = jmap.findByExactRole(mailboxes, 'sent');
  if (!sentMailbox) {
    throw new Error(
      'Could not find a Sent mailbox (no mailbox in this account carries the "sent" role), ' +
      'so there is nowhere to file the sent copy of this message. Nothing was sent.',
    );
  }

  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail', 'urn:ietf:params:jmap:submission'],
    methodCalls: [
      ['EmailSubmission/set', {
        accountId: session.accountId,
        create: {
          submission: {
            emailId,
            identityId: selectedIdentity.id,
            envelope: {
              mailFrom: { email: fromEmail },
              rcptTo: allRecipients.map(addr => ({ email: addr.email })),
            }
          }
        },
        // THE FILING IS A PATCH, NOT A REPLACEMENT: the send trades Drafts for Sent and
        // keeps every other label. Never add a whole-value `mailboxIds` beside these keys:
        // it would silently win and drop the labels.
        //
        // Removal BEFORE addition, so if the two keys ever name one mailbox the message
        // stays filed somewhere.
        onSuccessUpdateEmail: {
          '#submission': {
            [`mailboxIds/${draftsMailbox.id}`]: null,
            [`mailboxIds/${sentMailbox.id}`]: true,
            'keywords/$draft': null,
            'keywords/$seen': true,
          }
        }
      }, 'submitDraft']
    ]
  };

  const response = await jmap.makeRequest(request);
  const submissionResult = jmap.getMethodResult(response, 0);
  if (submissionResult.notCreated?.submission) {
    jmap.throwSingleSetError(submissionResult.notCreated.submission, 'submit draft');
  }

  const submissionId = submissionResult.created?.submission?.id;
  if (!submissionId) {
    throw new Error('Draft submission returned no submission ID');
  }

  // The receipt, after the submission so it can never influence the send. Embedded means
  // routed into a body list or marked inline.
  const embedded = buildUnionParts(email).filter(
    (u: UnionPart) => isImagePart(u.part) && (u.inBodyList || u.part?.disposition === 'inline'),
  );
  const embeddedBytes = embedded.reduce((sum, u) => sum + partBytes(u.part), 0);

  return {
    submissionId,
    sourceReferences: readSourceReferences(email),
    ...(embedded.length > 0 && { notes: [noteSentWithEmbedded(embedded.length, embeddedBytes)] }),
  };
}
