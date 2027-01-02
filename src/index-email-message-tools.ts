import { MEMO_FIELD_DESC } from './memo.js';
import { getDownloadDir } from './index-env.js';
import { lenientBool, ATTACHMENT_REF_DESC } from './index-shared-descriptions.js';
import { SENT_AT_DESC, LOCATION_FIELDS_DESC, FIELDS_TOOL_DESC, fieldsSchemaProperty, PREVIEW_SIZE_DESC, COMPACT_ATTACHMENT_DESC } from './index-email-read-descriptions.js';

// Shared by get_email and get_thread: without these a stripped body would read as verbatim.
const FIELDS_BODY_SIGNALS_DESC =
  ' A projected bodyText keeps its signals (bodyTextFromHtml, quotedBytesStripped, quotedStripSkipped, bodyTextUnavailable) unasked, and bodyHtmlSize beside bodyTextFromHtml or bodyTextUnavailable.';

// Shared by every tool that emits an attachment listing (#13).
const UNION_SCOPE_DESC =
  'Attachment entries include images embedded in the message body, not only "attached" files.';

// The two keys a simplified attachment entry gains for embedded images. Deliberately NOT
// on get_email_attachments: it returns raw JMAP parts, which have no derived flag. (#13)
const INLINE_PAIR_DESC =
  'Entries for embedded images carry two more keys. isInline:true means the server routed the part into the body or the sender marked it inline, so it also covers an ordinary file labelled inline. `cid` is its Content-ID, what a cid: reference in the HTML points at and what download_attachment takes as cid:<value>. Both are omitted when they do not apply (isInline is never false), and both are sender-declared like `name` and `contentType`: never a reason to treat a part as harmless.';

// Shared by every tool that shows a caller a Content-ID this server manages (get_email,
// get_email_attachments). The value looks stable within one response, which is why it
// needs saying. (#13)
const MINTED_CID_NONDURABILITY =
  'An identifier this server minted for a quoted image belongs to one stored message: a new reply or forward of the same original mints others, so pass one back only from the message you just read, and never author one.';

// Shared by get_email and get_thread (#73).
const STRIP_QUOTED_DESC =
  'It catches the usual markers only: leading ">" runs (">>" too), an "On <date>, <someone> wrote:" line above one, an Outlook From:/Sent:/To:/Subject: block, and "-----Original Message-----"; anything else is left unchanged. ' +
  '`quotedBytesStripped` is how many bytes went, and 0 means the body is whole; `quotedStripSkipped` means there was no text body (bodyTextUnavailable says why). A bodyHtml returned beside it is not stripped. Not with raw. ' +
  'It can over-reach: a ">" may be a markdown quote or a shell prompt, a pasted header block cuts to the end of the message, and a forwarded message below "-----Original Message-----" is cut, leaving only the covering note. If quotedBytesStripped looks too large for the message, re-read without the flag.';

export const GET_EMAIL_TOOLS = [
      {
        name: 'get_email',
        description: 'Get one email by ID, with its plain-text body; the HTML is left out and bodyHtmlSize gives its size in bytes. A message with no non-empty plain-text body is read as its HTML converted to text, links kept as "text [address]", and flagged bodyTextFromHtml:true; fields:["bodyHtml"] returns the original. When no bodyText can be returned, bodyTextUnavailable says why. A draft is never converted: an HTML-only draft returns its HTML as bodyHtml. verbose=true adds the HTML body, which can be very large; raw=true returns the JMAP object. ' + MEMO_FIELD_DESC + ' stripQuoted drops quoted reply history from bodyText. date is local time with a UTC offset (e.g. 2026-03-02T08:00:00+10:00); raw=true gives JMAP\'s UTC. ' + SENT_AT_DESC + ' ' + LOCATION_FIELDS_DESC + ' ' + UNION_SCOPE_DESC + ' ' + INLINE_PAIR_DESC + ' ' + MINTED_CID_NONDURABILITY +
          ' Reading a draft also returns bodyHash, which edit_draft needs to write or clear its body. This is the only read that issues one (draft_email\'s result and a body edit\'s result carry one too); get_thread never does, and raw:true returns neither field. When it cannot be issued, bodyHashWithheld says why, never silence. Two reasons name the read to make, because this one did not show the whole body: a read that left out a body part the draft carries (a default read of a draft with text and HTML parts among them: read fields:["bodyText","bodyHtml","bodyHash"] or verbose:true), and stripQuoted:true. The others say to recreate the draft, since no hash could be spent on it: a part returned truncated or with an encoding problem, a body part no read returns, or two parts of one text type in a list. ' +
          FIELDS_TOOL_DESC + ' Here fields:["bodyHtml"] returns the HTML body alone, the way to read a large HTML draft within the output limit. A projection naming a body field or bodyHash brings bodyHash or bodyHashWithheld along; on a draft this server wrote, which stores a text part beside its HTML, fields:["bodyHtml"] withholds the hash and names the read to make.',
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'ID of the email to retrieve',
            },
            verbose: {
              type: ['boolean', 'string'],
              description: lenientBool('Include the HTML body. It can run past 50K characters on a marketing or rich email, so use it only when you need the HTML.'),
            },
            fields: fieldsSchemaProperty(FIELDS_BODY_SIGNALS_DESC),
            stripQuoted: {
              type: ['boolean', 'string'],
              description: lenientBool('Remove quoted reply history from bodyText (one converted from HTML included), for a message deep in a long thread; off by default. ' + STRIP_QUOTED_DESC),
            },
            raw: {
              type: ['boolean', 'string'],
              description: lenientBool('Return original JMAP response instead of simplified format'),
            },
          },
          required: ['emailId'],
        },
      },
];

export const ATTACHMENT_AND_THREAD_TOOLS = [
      {
        name: 'get_email_attachments',
        description: 'List an email\'s parts as raw JMAP part objects (partId, blobId, type, size, name, disposition, cid), not the simplified shape. An unknown emailId is refused, not answered with an empty list. ' + UNION_SCOPE_DESC + ' A body-embedded part usually has disposition:null, and nothing here tells it from an attached file: the isInline flag is only on get_email (and get_thread with includeBodies), so check there before acting on an entry, e.g. before passing its blobId to edit_draft removeAttachments, which would strip an image the body still shows. ' + MINTED_CID_NONDURABILITY + ' An entry\'s partId or blobId is the durable attachmentId, for download_attachment and for an attachments item (emailId + attachmentId, which needs FASTMAIL_ALLOW_BLOB_ATTACH). download_attachment\'s entry numbers count from this listing, the first entry being "0"; they shift whenever the listing does, and attaching a part to outgoing mail refuses one.',
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'ID of the email',
            },
            raw: {
              type: ['boolean', 'string'],
              description: lenientBool('Return the JMAP attachments array alone. The entries are raw either way, so raw changes only which parts are listed: it drops the body-embedded ones. How many were withheld comes as a separate second message. download_attachment entry numbers always count from the full listing, never from this one.'),
            },
          },
          required: ['emailId'],
        },
      },
      {
        name: 'download_attachment',
        description: 'Download an email attachment. With path, saves it to disk and returns the path and size; a file already there is overwritten without asking, and the result says it replaced an existing file. Without path, returns a download URL, which must be fetched with the account\'s API token in an "Authorization: Bearer" header.',
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'ID of the email',
            },
            attachmentId: {
              type: 'string',
              description: 'Which part to use. ' + ATTACHMENT_REF_DESC,
            },
            path: {
              type: 'string',
              description: `Destination file path to write the attachment to, never a file to read. Absolute or relative; a relative path resolves against ${getDownloadDir() || '~/Downloads/fastmail-mcp/'} (FASTMAIL_DOWNLOAD_DIR), so a bare filename lands there. A path outside that directory, by traversal or symlink, is refused; to save elsewhere, set FASTMAIL_DOWNLOAD_DIR to that root. Parent directories are created.`,
            },
          },
          required: ['emailId', 'attachmentId'],
        },
      },
      {
        name: 'get_thread',
        description: 'Get every email in a conversation thread: metadata and preview, no bodies, unless includeBodies=true, which returns each message\'s text body in the same call. Use that (ideally with stripQuoted) to read a whole conversation rather than one get_email per message. raw=true returns the JMAP objects. ' + MEMO_FIELD_DESC + ' date is local time with a UTC offset (e.g. 2026-03-02T08:00:00+10:00); raw=true gives JMAP\'s UTC. ' + SENT_AT_DESC + ' ' + LOCATION_FIELDS_DESC + ' ' + PREVIEW_SIZE_DESC + ' Drafts are excluded by default; a note says how many are hidden, so you can tell a draft reply exists, except under raw=true, where they are hidden silently. A draft only in Trash is neither shown nor counted. includeDrafts=true includes them. ' + COMPACT_ATTACHMENT_DESC + ' Under includeBodies each message also carries its attachment entries. ' + UNION_SCOPE_DESC + ' ' + INLINE_PAIR_DESC + ' ' + FIELDS_TOOL_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            threadId: {
              type: 'string',
              description: 'ID of the thread/conversation',
            },
            includeDrafts: {
              type: ['boolean', 'string'],
              description: lenientBool('Include draft messages (default false).'),
            },
            includeBodies: {
              type: ['boolean', 'string'],
              description: lenientBool('Return each message\'s bodyText with its metadata, in one call. HTML is not returned (raw=true carries an HTML-only message\'s HTML). A message with no non-empty plain-text part comes back as its HTML converted to text, flagged bodyTextFromHtml:true with bodyHtmlSize; when there is no bodyText, bodyTextUnavailable says why and what to read instead. Drafts are never converted, and hidden drafts are dropped before bodies are read. The bodies together are capped at 100000 bytes: over that the call fails, naming the largest messages, rather than truncating one. Each message\'s attachment entries come too and are not counted in the cap; their sender-supplied names and Content-IDs can be long, so on an attachment-heavy thread project them away with fields (e.g. fields:["id","from","date","bodyText"]).'),
            },
            stripQuoted: {
              type: ['boolean', 'string'],
              description: lenientBool('Requires includeBodies. Removes quoted history from every returned bodyText, leaving each message\'s new text. Quotes stripped from the oldest message may be the only copy of earlier mail. ' + STRIP_QUOTED_DESC),
            },
            fields: fieldsSchemaProperty(' bodyText is filled only under includeBodies, and bodyHtml never; without includeBodies, a projected bodyTextSize brings bodyHtmlSize along on a message with no plain-text part.' + FIELDS_BODY_SIGNALS_DESC),
            raw: {
              type: ['boolean', 'string'],
              description: lenientBool('Return original JMAP response instead of simplified format'),
            },
          },
          required: ['threadId'],
        },
      },
];
