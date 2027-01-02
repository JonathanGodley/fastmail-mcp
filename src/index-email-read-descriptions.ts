import { LENIENT_LIST_DESC } from './index-shared-descriptions.js';

// The simplified location + status fields, shared by every read tool. The rare
// unresolvedMailboxIds field is intentionally NOT here (docs/reference/responses.md only, not this per-call
// surface). (#49)
export const LOCATION_FIELDS_DESC =
  '`roles` says where a message is filed, as JMAP roles: inbox, archive, sent, drafts, trash, junk (the folder shown as "Spam"; there is no "spam" role). `mailboxes` holds folder names, which the user can rename, so never identify a folder by one. The two are the same set (a message can be in several) but not aligned by position, since a custom folder has no role: test membership, e.g. roles.includes("trash"). The is* flags are status, not location: a draft in Trash reads isDraft:true with roles:["trash"]. isAnswered/isForwarded appear only when true.';

// Shared by the compact-listing read tools. Names the trap behind #59: concluding from a
// `preview` and a large `size` that the body's content was absent, without get_email.
export const PREVIEW_SIZE_DESC =
  '`preview` is a snippet of about 256 characters, not the body. `bodyTextSize` is the whole text body in bytes, quoted history included; a message with no plain-text part carries `bodyHtmlSize` instead. When either is much larger than the preview, read get_email before concluding something is absent. `size` is the whole message with attachments and images, not a body length.';

// The `fields` projection: one sentence in the tool description (why you would reach for
// it), the full contract in the parameter description. (#69, #79)
export const FIELDS_TOOL_DESC =
  '`fields` returns only the fields you name, for when the default shape is too large for one response.';

export const SENT_AT_DESC =
  'sentAt is the send time the sender claims (its Date header), rendered like date and unverified, so it can be wrong or forged; date is when Fastmail received the message.';

// The part of the `fields` contract every read tool shares; what a tool fills, or keeps
// alongside a projected body, is said by the tool's own suffix.
const FIELDS_PARAM_DESC =
  'Return only these simplified fields, e.g. ["id","subject","from","date","threadId"], to keep a many-message read inside one response. Names must match the simplified field names exactly (camelCase); an unknown name is refused with the valid list. An empty array is refused; omit it for the default shape. Not with raw:true. A field a message lacks is absent, so a projection can come back as {}. Naming mailboxes or roles also brings unresolvedMailboxIds when an id could not be resolved.';

export function fieldsSchemaProperty(suffix: string) {
  return {
    type: ['array', 'string'],
    items: { type: 'string' },
    description: FIELDS_PARAM_DESC + suffix + LENIENT_LIST_DESC,
  };
}

// Shared by the reads that fetch no attachment parts (list_emails, search_emails, default
// get_thread). Without it, hasAttachment:false reads as "no images". (#13)
export const COMPACT_ATTACHMENT_DESC =
  'These results carry hasAttachment but no attachment entries, and hasAttachment is a server heuristic that ignores small decorative images, so a message whose only picture is embedded in its body can read hasAttachment:false. Read get_email (or get_thread with includeBodies) for the parts.';
