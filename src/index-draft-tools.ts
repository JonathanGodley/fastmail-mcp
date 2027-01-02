import { getAttachDir, getAllowBlobAttach } from './index-env.js';
import { ATTACHMENT_REF_DESC, LENIENT_OBJECT_LIST_DESC, MAILBOX_REF_FORMS, SIGNATURE_IS_SIGN_OFF_DESC, LENIENT_LIST_DESC, lenientBool } from './index-shared-descriptions.js';

// Shared `attachments` schema + description for the compose tools. Read getAttachDir() and
// getAllowBlobAttach() at module load (same as the download `path` description reads
// getDownloadDir()), and render an honest disabled clause for whichever source is off —
// attachments have no fallback default the way downloads do, so we must not print a phantom
// root, and a caller must not be sent at a source this server would refuse.
function attachmentsDescription(forEdit: boolean): string {
  const dir = getAttachDir();
  const gate = dir
    ? `path: files must resolve within ${dir} (FASTMAIL_ATTACH_DIR); a relative path resolves against it.`
    : `path is disabled until FASTMAIL_ATTACH_DIR is set (restart to enable).`;
  const blobGate = getAllowBlobAttach()
    ? `blobId and emailId+attachmentId are enabled (FASTMAIL_ALLOW_BLOB_ATTACH=true): they read nothing off disk, and no size cap applies.`
    : `blobId and emailId+attachmentId are disabled until FASTMAIL_ALLOW_BLOB_ATTACH=true is set (restart to enable).`;
  const base =
    `Items { path | blobId | emailId+attachmentId, name?, contentType?, cid? }, each naming exactly one source: path (a local file, read and uploaded), blobId (content already in the account; name required), or emailId with attachmentId (a part of an existing message). ` +
    `${gate} ${blobGate} ` +
    `contentType defaults from the extension or the part's own type; one you give is sent as-is, right or wrong. ` +
    `Give an item a cid to embed it, referenced from htmlBody as <img src="cid:THE_CID">; an item nothing displays is still attached as an ordinary file, and the result says so. ` +
    `Local files are capped at ~25 MB each, ~45 MB in all; Fastmail's own limit governs the rest.`;
  if (!forEdit) return base;
  return base +
    ` These are added to the draft's attachments; remove some with removeAttachments, or all with clearFields:['attachments'] (not in the same call as attachments).`;
}

// The item schema is FLAT, with the exactly-one-source rule stated in prose: item-level
// `oneOf` branches would hide the key list for no enforcement gain, since the SDK does not
// validate inputSchema and coerceAttachments is the only real gate. (A TOP-LEVEL oneOf would
// leave `properties` undefined and make assertKnownParams reject every call.) No `required`:
// no single key is required on every item.
function attachmentsSchemaProperty(forEdit: boolean, leadIn = '') {
  return {
    type: ['array', 'string'],
    items: {
      type: 'object',
      properties: {
        path: { type: 'string', description: 'Source file to read off this machine and upload: within FASTMAIL_ATTACH_DIR, absolute or relative to it. (download_attachment\'s `path` is the opposite: a destination.) One of the three sources.' },
        blobId: { type: 'string', description: 'A blob already in this account, referenced rather than uploaded (needs FASTMAIL_ALLOW_BLOB_ATTACH). It has no filename, so `name` is required; contentType is inferred from it. One of the three sources.' },
        emailId: { type: 'string', description: 'Message whose part to attach, together with attachmentId (needs FASTMAIL_ALLOW_BLOB_ATTACH): the way to forward some of another message\'s attachments. Name and type default to the part\'s own. One of the three sources.' },
        attachmentId: { type: 'string', description: 'The part of emailId to attach. ' + ATTACHMENT_REF_DESC },
        name: { type: 'string', description: "Filename recipients see: defaults to the file's basename or the part's name; required with blobId." },
        contentType: { type: 'string', description: 'MIME type, e.g. application/pdf. Defaults from the file extension, from `name` (blobId), or from the part itself.' },
        cid: { type: 'string', description: 'Content-ID to embed this item under, referenced from htmlBody as <img src="cid:THE_CID">: up to 64 letters, digits, dots, dashes or underscores, distinct per item ("cid:logo" and "<logo>" are normalised). ii-<hex>@inline.invalid is reserved for this server.' },
      },
    },
    description: leadIn + attachmentsDescription(forEdit) + LENIENT_OBJECT_LIST_DESC,
  };
}

// The mailbox a draft is filed into, shared by nothing else: draft_email's mode:'new' is
// the only place that picks a save destination without moving anything.
const DRAFT_MAILBOX_PARAM_DESC =
  'Mailbox to save the draft into; defaults to the mailbox with the drafts role. It sets no From ' +
  'or recipients. A draft saved anywhere but Drafts cannot be sent until it is moved back there ' +
  'with move_email, so use this to park a draft, not for one you are about to send. ' + MAILBOX_REF_FORMS;

// The recipient lists (to/cc/bcc/replyTo on draft_email and edit_draft) FAIL CLOSED through
// coerceStringArrayStrict. Said on the surface because a dropped recipient field turns into
// an outcome the caller would not question: a reply that quietly reverts to reply-all, an
// edit that reports success while changing nothing. All four fields go through the same
// coercion, so this is appended to each tool's `to` only, and cc, bcc and replyTo point there.
//
// WHAT AN EMPTY WHOLE VALUE MEANS IS NOT SAID HERE, and must not be: the answer differs
// between the two tools (draft_email reads it as absence, edit_draft refuses it), so each
// tool says it once. So does the entry syntax, on each tool's `to`.
const RECIPIENT_LIST_STRICT_DESC =
  ' A value that cannot be read as a list of addresses rejects the whole call naming this parameter; it is never ignored. A non-string or blank entry is rejected by index.';

const RECIPIENT_SPLIT_DESC =
  ' A string or an array entry naming several is split at each ";" or comma between them, and after an address that starts a recipient (ann@example.com via List <list@example.com> is two), so put a display name holding a comma, a ";" or an address in double quotes: "Smith, John" <john@example.com>.';

// The hand-rolled threading hazard, stated on draft_email's inReplyTo; references points to
// it. The splinter behaviour was observed (#68).
const THREAD_SPLINTER_DESC =
  'Threading hazard: Fastmail also threads by subject. A draft carrying these headers under a subject that does not match the thread\'s gets a new thread, later drafts replying to the same message join that one even with the right subject, and deleting the drafts does not undo it. It shows only in the Fastmail UI (recipients thread normally, and sending resolves it). To reply on a thread, prefer mode:\'reply\'.';

// The bound on what a quoted or forwarded body pulls along with it, stated on draft_email
// because it is a bytes-out disclosure. Reply and forward differ only in the escape hatch
// they offer — omit {{quote}}, or ride as .eml — never in the bound itself (#13).
const CARRIED_IMAGE_BOUND_DESC =
  'A part is carried when the original\'s body references it and its sender declared it an image (image/*); that type is not verified, and there is no size or count limit.';

const JOIN_RESULT_DESC =
  'The result shows each join: the lines around every inserted block, and the spacing there (blank lines in text, the markup either side in html). Check it for a closing line of yours above the signature, spacing unlike the canonical shape, the signature below the history, and prose below {{forward}}. Join lines are display text, never input for bodyEdits.find; to repair a join, pass the result\'s bodyHash to edit_draft with bodyEdits.';

export const DRAFT_TOOLS = [
      {
        name: 'draft_email',
        description: 'Compose a draft: a new message, a reply or a forward (see mode); the only tool that composes one. It always saves a draft and never sends: review it, then send it with send_draft. (A calendar write can also make the server email an event\'s attendees from this account; see `notify` on the calendar write tools.) ' +
          'Nothing is placed without its token: {{signature}} places the sign-off, {{quote}} a reply\'s history and {{forward}} a forward\'s, so a reply without {{quote}} is stored without the conversation (the result says so). Each mode takes only its own history token. ' + SIGNATURE_IS_SIGN_OFF_DESC +
          ' Tokens expand once, at write: the stored draft is the finished message and holds no token. A block goes at the token\'s exact position with nothing added around it, so the spacing is yours. The canonical shape puts the sign-off above the history with one blank line (text) or one empty block (HTML) between, e.g. a reply htmlBody "<p>Agreed, Friday works.</p><div>{{signature}}</div><div><br></div>{{quote}}"; a forward is the same with {{forward}}, and a new message ends at the signature. ' + JOIN_RESULT_DESC +
          ' The result carries bodyHash for edit_draft, or bodyHashWithheld saying why not. ' +
          'Put tokens between elements: the scan is raw text, so a token inside an attribute, comment or non-text element expands there. Put each token in both parts, or supply one part: an htmlBody alone gets a text alternative derived from it, a textBody alone ships no HTML. {{ quote }} with inner spaces is the token, and {quote} with single braces is plain text; a near-miss spelling or a repeated token is refused. To write the braces as text, escape them ("\\\\{{" in JSON); the backslash is consumed only before signature, quote or forward. A stripQuoted read of a forward hides any prose placed below {{forward}}; below {{quote}} it survives. ' +
          'A reply is reply-all by default and also carries the original\'s Bcc; naming to or cc turns both carries off (see to, cc and bcc). The result reports the to, cc and bcc stored. ' +
          'On send, send_draft marks exactly the copy given as originalEmailId answered or forwarded; a forward of an original with no usable Message-ID cannot be marked, and the result says so. ' +
          'Quoted and forwarded HTML is sanitised (scripts, styles and event handlers removed; remote images kept) and re-sent under your From. Images the original displayed are re-sent to this draft\'s recipients, so a reply or forward can send image data you never attached. ' + CARRIED_IMAGE_BOUND_DESC +
          ' They ride in the block only when htmlBody is non-blank and holds the history token; otherwise a reply drops them and a forward attaches them (not with includeOriginalAttachments:false), and the result says how many. Omit {{quote}} and nothing of the original is re-sent. To embed an image of your own, give an attachments item a cid. An identity signature showing an embedded (cid:) image is refused in an html body unless an attachments item supplies that cid.',
        inputSchema: {
          type: 'object',
          properties: {
            mode: {
              type: 'string',
              enum: ['new', 'reply', 'forward'],
              description: 'Required, with no default. "new": a fresh message, no history token. "reply": threads against originalEmailId (In-Reply-To/References, "Re: " subject, reply-all recipients) and takes {{quote}}. "forward": a new conversation carrying originalEmailId and its attachments, recorded in X-Forwarded-Message-Id; needs `to`, and takes {{forward}} or asAttachment.',
            },
            originalEmailId: {
              type: 'string',
              description: 'mode:\'reply\' and mode:\'forward\' only, and required on both: the ID of the message being replied to or forwarded. Refused on mode:\'new\'.',
            },
            to: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'Recipients. Required on a forward. On a reply it defaults to the original\'s Reply-To, else its From, and naming to turns reply-all off: no cc or Bcc is carried, so pass it to answer one person and omit it to answer everyone. On every recipient field here an empty value ([] or "") counts as omitted. Each entry is "Name <email>" or a bare address.' + RECIPIENT_SPLIT_DESC + LENIENT_LIST_DESC + RECIPIENT_LIST_STRICT_DESC,
            },
            cc: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'CC. On a reply it defaults to reply-all: the original\'s To and CC, minus your own identities and anyone already in to, deduplicated, and left out when nobody remains. That default runs only when you name neither to nor cc; naming cc turns off the cc and Bcc carry, while an absent to still defaults. Entries, accepted forms and an empty value as `to`.' + LENIENT_LIST_DESC,
            },
            bcc: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'BCC. On a reply it defaults to the original\'s own Bcc list, whole and in order (your identities and anyone in to or cc are not removed), whenever the original carries a Bcc header, wherever it came from. Received mail normally has none, so this is usually your own sent copy: read the BCC the result reports. That default runs only when you name neither to nor cc; naming bcc replaces the carried list and leaves the to and cc defaults running. Entries, accepted forms and an empty value as `to`.' + LENIENT_LIST_DESC,
            },
            from: {
              type: 'string',
              description: 'Sender; defaults to the account\'s primary address. A bare address or "Name <email>": the address must match one of your verified identities, and it picks whose signature {{signature}} expands to. The name is not checked and is written as given; without one, the identity\'s configured name is used. A wildcard identity ("*@example.com") cannot send as its pattern: passing the pattern is refused, and so is omitting from when the default identity is a wildcard. Name a concrete address in its domain, which the wildcard still verifies and signs; give your own display name too, or every address in the domain carries its one configured name.',
            },
            replyTo: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'Reply-To addresses (replies go here instead of to the sender). Entries, accepted forms and an empty value as `to`.' + LENIENT_LIST_DESC,
            },
            mailbox: {
              type: 'string',
              description: 'mode:\'new\' only. ' + DRAFT_MAILBOX_PARAM_DESC,
            },
            subject: {
              type: 'string',
              description: 'Optional. A reply inherits "Re: <original subject>" and a forward "Fwd: <original subject>", never doubled ("Re[2]:" and "RE :" count as prefixed); a blank one counts as omitted. A changed subject detaches the draft from its conversation in the Fastmail UI until it is sent; recipients still thread. A mode:\'new\' subject starting "Re:", "Fwd:" or "Fw:" is stored as written with a note, since mode:\'new\' writes no threading headers: use reply or forward with originalEmailId, or pass inReplyTo/references (which silences the note).',
            },
            textBody: {
              type: 'string',
              description: 'Plain-text body, for a plain message or as your own text alternative beside htmlBody. A CDATA section is refused.',
            },
            htmlBody: {
              type: 'string',
              description: 'HTML body, the preferred format; given both, clients render this one. Given alone, a text alternative is derived from the expanded HTML: an image gives its alt text, an embedded (cid:) one with none gives "[image]", a remote one with none gives nothing. Only a non-blank htmlBody holding the history token carries the original\'s images in the block. Pass real markup: an entirely HTML-escaped body, or a CDATA section, is refused.',
            },
            inReplyTo: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'mode:\'new\' only: Message-IDs to reply to, for a message not in this account (mode:\'reply\' sets them itself).' + LENIENT_LIST_DESC + ' ' + THREAD_SPLINTER_DESC,
            },
            references: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'mode:\'new\' only: Message-IDs for the References header (mode:\'reply\' sets them itself). The threading hazard under inReplyTo applies here too.' + LENIENT_LIST_DESC,
            },
            asAttachment: {
              type: ['boolean', 'string'],
              description: lenientBool('mode:\'forward\' only: attach the original whole, byte for byte, as a .eml instead of inline (default false). It exposes the full headers: the Received chain, authentication results and, for a message from Sent, any Bcc recipients, which an inline forward would not. Use it instead of {{forward}}, not with it. With no body of yours, "Forwarded message attached." is written.'),
            },
            includeOriginalAttachments: {
              type: ['boolean', 'string'],
              description: lenientBool('mode:\'forward\' only: carry the original\'s regular attachments (default true; with asAttachment they ride inside the .eml). Images the forwarded block displays are carried regardless.'),
            },
            attachments: attachmentsSchemaProperty(false, "New attachments to add (a forward carries the original's own; see includeOriginalAttachments). "),
          },
          required: ['mode'],
        },
      },
      {
        name: 'edit_draft',
        description: 'Edit a draft. Only the fields you pass change; an empty value is refused, so name a field in clearFields to clear it (a cleared draft may not be sendable). ' +
          'The body you supply is stored exactly as written: nothing is appended, removed or recognised in it. To keep a reply\'s quote or a forward\'s block, hand the whole body back with your edits made in it; a body sent without the quote drops it, with no warning. bodyEdits changes part of the body without handing the rest back. The one exception is expandSignature:true. A mistyped {{...}} token is stored as written, braces showing, and noted, not refused (see expandSignature). ' +
          'An edit that writes or clears a body needs bodyHash, which proves your copy is current; a wrong or missing one is refused. Metadata-only edits (subject, recipients, attachments) need none and leave the bodies alone, though an attachment edit can make a hash you hold stale: the next body edit is then refused, and you re-read. ' +
          'The text body is a fallback of the HTML: an htmlBody-only edit regenerates it, discarding a custom textBody (the result says so); a textBody-only edit, or clearing textBody, while htmlBody exists is refused; clearing htmlBody makes the draft plain text, and htmlBody on a text-only draft makes it HTML. A forward draft stays one through every edit (see clearFields). ' +
          'Each edit creates a replacement draft with a new id and destroys the old one, as the Fastmail web app does. The replaced draft is not recoverable: nothing goes to Trash, so a body you replace is gone. Threading headers, attachments and keywords carry over. A draft filed outside Drafts is edited in place there; one in Trash is refused. ' +
          'A body edit\'s result gives the saved body sizes, noting a text part derived from the html, and the bodyHash for your next edit. When it withholds the hash it says why: re-read after an edit whose body is text derived from html or whose read-back failed; recreate the draft when its body is one no hash can be spent on (a part flagged truncated or with an encoding problem, a body part no read returns, or two parts of one text type in a list). ' +
          'Embedded (cid:) images: one the edited body still displays keeps its identifier; one it no longer displays is removed if this server put it there, and otherwise becomes a regular attachment; the result says what stays embedded. A body part that is neither text nor a carriable image, audio, video or message, or two interleaved parts of one text type, cannot be rebuilt and is refused: recreate the draft.',
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: "The ID of the draft email to edit (this draft's own id).",
            },
            to: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'Replacement recipients. Each entry is "Name <email>" or a bare address.' + RECIPIENT_SPLIT_DESC + LENIENT_LIST_DESC + RECIPIENT_LIST_STRICT_DESC,
            },
            cc: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'Replacement CC. Entries and accepted forms as `to`.' + LENIENT_LIST_DESC,
            },
            bcc: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'Replacement BCC. Entries and accepted forms as `to`.' + LENIENT_LIST_DESC,
            },
            from: {
              type: 'string',
              description: 'Replacement sender: a bare address or "Name <email>", the address matching one of your verified identities (the name is not checked). A name you write wins; a bare address keeps the draft\'s stored name, or, for an address the draft holds no name for, writes that identity\'s. A display name can be replaced, never removed. Omitting from keeps the draft\'s address and its name (or writes that identity\'s name where the draft holds none), wildcard identity or not; only a draft with no From while the default identity is a wildcard ("*@example.com") is refused, and so is passing the pattern itself: give a concrete address in its domain.',
            },
            subject: {
              type: 'string',
              description: 'Replacement subject. A "Re:", "Fwd:" or "Fw:" subject on a draft with no threading headers draws a note: an edit cannot add them, so to thread, compose a new draft with draft_email in reply or forward mode and delete this one.',
            },
            textBody: {
              type: 'string',
              description: 'Replacement plain-text body, stored exactly as written: on a text-only reply or forward it replaces the quoted original unless you include it. Needs bodyHash. A CDATA section is refused.',
            },
            htmlBody: {
              type: 'string',
              description: 'Replacement HTML body, stored exactly as written: on a reply or forward it replaces the quoted original unless you include it, so hand back the whole body you read. Needs bodyHash. The text fallback derived from it uses each image\'s alt text, and \"[image]\" for an embedded one with none. Keep the draft\'s <img src=\"cid:...\"> references to keep those images showing, and never invent one. Pass real markup: an entirely HTML-escaped body, or a CDATA section, is refused.',
            },
            bodyEdits: {
              type: ['array', 'string'],
              items: {
                type: 'object',
                properties: {
                  find: { type: 'string', description: 'Required. The exact text to replace, as the stored body holds it; must occur exactly once. Never trimmed.' },
                  replace: { type: 'string', description: 'Required. What to put in its place, stored as written; an empty string deletes the match.' },
                },
                required: ['find', 'replace'],
              },
              description: "Change part of the body without handing the rest back: exact find/replace ops on the stored body (the HTML if the draft has one, markup and entities such as &amp; included, else the text), each find located before anything is replaced. Each find is matched raw and must occur exactly once; no match, several, an empty find or overlapping finds are refused. Everything outside the matches is kept byte for byte, quoted history and embedded images included; an html draft's text fallback is regenerated, and a replace that drops a cid: reference counts as a body edit dropping it. Not with htmlBody, textBody or clearing either. Needs bodyHash. Under expandSignature:true only a {{signature}} in a replace expands. The result reports each op's offset and matched and replacement sizes (UTF-16 code units)." + LENIENT_OBJECT_LIST_DESC,
            },
            bodyHash: {
              type: 'string',
              description: "Proof that your copy of the body is current: the `bodyHash` from get_email, or from the draft_email or edit_draft result that saved this draft. Required on an edit that writes or clears a body or applies bodyEdits; ignored otherwise. It guards against lost updates only: it passes an edit that replaces the whole body. When get_email withholds it because no edit can be made against this body, recreate the draft.",
            },
            replyTo: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'Replacement Reply-To addresses (replies go here instead of to the sender). Entries and accepted forms as `to`.' + LENIENT_LIST_DESC,
            },
            expandSignature: {
              type: ['boolean', 'string'],
              description: lenientBool("Expand a {{signature}} in the body this edit writes, or in a bodyEdits replace, into the identity's sign-off. Off by default: without it the body is stored character for character, {{signature}} included, so a placeholder planted in quoted text never triggers a rewrite. " + SIGNATURE_IS_SIGN_OFF_DESC + " Put it where your message ends: canonically above the history you hand back, with one blank line (text) or one empty block (HTML) between, e.g. htmlBody \"<p>Agreed, Friday works.</p><div>{{signature}}</div><div><br></div>\" then the quoted original. The block goes at the token with nothing added around it, so the spacing is yours. " + JOIN_RESULT_DESC + " With true, no {{signature}}, or the same token twice in a part, is refused; put it in both parts, or supply one (an htmlBody alone gets a derived text part, a textBody alone ships no HTML). A signature showing an embedded (cid:) image is refused in an html body unless an attachments item supplies that cid. {{quote}} and {{forward}} never expand here: they are stored as typed. A near-miss ({{Signature}}, {{{signature}}}) or a {{...}} naming no token ({{sig}}) is stored as written, braces showing, and noted rather than refused, flagged or not. Notes name only what this edit added: anything the stored body already held passes in silence, and each spelling is named once per edit. To store the braces as text under this flag, escape them (\"\\\\{{\" in JSON): the backslash is consumed and a bare {{signature}} stored, which expands again only on a later flagged edit; an escaped {{quote}} or {{forward}} keeps its backslash. Unflagged, an escape is stored as written, backslash included."),
            },
            attachments: attachmentsSchemaProperty(true),
            removeAttachments: {
              // A type union rather than a `oneOf`: the form a simple validator is likeliest
              // to read, which is the point of declaring the string form at all.
              type: ['array', 'string'],
              items: { type: 'string' },
              description: LENIENT_LIST_DESC.trimStart() + " Attachments to remove, by blobId (from get_email_attachments) or unique name, images embedded in the body included. Removing an image the surviving body still displays is refused: drop its <img> in the same call. A string splits on every comma, so a name holding one must go in an array.",
            },
            clearFields: {
              // The `enum` stays in `items`, not on the property: `items` constrains ARRAY
              // instances only, so the string form passes through to validateClearFields,
              // which raises the same named rejection over the coerced array.
              type: ['array', 'string'],
              items: { type: 'string', enum: ['to', 'cc', 'bcc', 'replyTo', 'subject', 'textBody', 'htmlBody', 'attachments', 'forwardedMessageId'] },
              description: LENIENT_LIST_DESC.trimStart() + " Fields to clear: to, cc, bcc, replyTo, subject, textBody, htmlBody, attachments, forwardedMessageId (not from), none also passed as a value. Clearing a body needs bodyHash. attachments takes off every part, embedded images included, and is refused while the surviving body still shows one. forwardedMessageId de-forwards the draft, so send_draft will not mark the original forwarded (on a forward draft its recorded sourceEmailId goes too); it leaves the forwarded block in the body, and deleting that block alone does not de-forward.",
            },
          },
          required: ['emailId'],
        },
      },
      {
        name: 'send_draft',
        description: 'Send an existing draft. This is the only tool that sends a composed message; a calendar write can also make the server email an event\'s attendees or organizer (an invitation, an update, a cancellation or a reply), see `notify` on create_calendar_event, update_calendar_event and delete_calendar_event. The draft needs recipients and a From that is a real address, not a wildcard pattern ("*@example.com"); edit it with an explicit from first. ' +
          'It must be in the Drafts folder: a draft moved anywhere else is refused, saying where it is; move it back with move_email. A draft in Drafts that also carries a label sends and keeps the label: the send swaps Drafts for Sent and leaves every other label and any Inbox membership. Drafts and Sent are found by role, not name; with either missing it refuses before sending, as it does for a draft whose filing cannot be read. ' +
          'The draft keyword is removed after sending. An HTML-only draft sends as-is; a blank body part anywhere in the draft is refused. ' +
          'Sending a reply (In-Reply-To) marks its original answered and read, and sending a forward (X-Forwarded-Message-Id) marks it forwarded and read. A draft from draft_email\'s reply or forward mode marks exactly the copy it was composed from; otherwise the original is found by Message-ID, best-effort, and the result says whether it was marked and, if not, why. A draft with neither header marks nothing. The result also counts the embedded (cid:) images sent; it never refuses a draft over them.',
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'The ID of the draft email to send',
            },
          },
          required: ['emailId'],
        },
      },
];
