// Shared Email/get property lists; keep in sync per CONTRIBUTING.md (JMAP properties).
// COMPACT: list/search tools and getThread. `textBody` fetches only the part STRUCTURE,
// not content, for the `bodyTextSize` hint (#59).
export const EMAIL_PROPERTIES_COMPACT = [
  'id', 'subject', 'from', 'to', 'cc', 'bcc', 'replyTo', 'receivedAt',
  'preview', 'keywords', 'threadId', 'messageId', 'references', 'inReplyTo',
  'hasAttachment', 'header:List-Unsubscribe', 'header:List-Unsubscribe:asURLs', 'blobId', 'size', 'mailboxIds',
  'textBody', 'sentAt',
] as const;

// VERBOSE: superset with body properties, for verbose mode, getEmailById and getThread's
// includeBodies mode (#74). The two provenance headers are deliberately VERBOSE-tier, not
// COMPACT: their values matter only when operating on one draft, so an ordinary thread
// read does not surface them.
export const EMAIL_PROPERTIES_VERBOSE = [
  ...EMAIL_PROPERTIES_COMPACT,
  'htmlBody', 'attachments', 'bodyValues',
  'header:X-Forwarded-Message-Id:asMessageIds',
  'header:X-Fastmail-MCP-Source-Id:asText',
] as const;

// Do not trim this list per-call. `disposition`/`cid` drive draft_email's forward-mode
// true-inline drop (#30). `type` drives buildUnionParts (#13): a part with no type reads
// as body text, so dropping it empties the embedded-image half of the listing SILENTLY.
export const EMAIL_BODY_PROPERTIES = ['partId', 'blobId', 'type', 'size', 'name', 'disposition', 'cid'] as const;
