import { MAILBOX_REF_FORMS, LENIENT_LIST_DESC, MAILBOX_LIST_COMMA_DESC, lenientBool } from './index-shared-descriptions.js';

const labelMailboxesDesc = (verb: 'add' | 'remove') =>
  `Mailboxes to ${verb} as labels. Each entry: ` + MAILBOX_REF_FORMS + ' One failing entry refuses the whole call.' +
  LENIENT_LIST_DESC + MAILBOX_LIST_COMMA_DESC;

// Shared by every tool that changes a message's filing, delete included.
const SEEN_AGGREGATE_DESC =
  'The read state can flip to read: a message shows as read only when every mailbox copy of it is, so dropping an unread copy (typically the Inbox one) can make it read.';

// Shared by all four label tools (#133): the namespace, which a caller cannot infer from
// "label" alone.
const LABEL_NAMESPACE_DESC =
  ' Labels are the Inbox and your own labels; naming a folder (any other role mailbox) is refused. The Inbox counts as a label: removing it archives the message, and adding it puts the message back in the Inbox.';

// Shared by remove_labels and bulk_remove_labels: where a message lands when its last
// mailbox is removed, which a caller cannot otherwise predict.
// The Scheduled re-assert caveat is the same hazard as #130 (filed for archive_email);
// unmeasured on this path.
const LABEL_REMOVAL_RESCUE_DESC =
  ' Removing the last mailbox a message is in files it in Archive (found by role) instead. A label the message does not carry changes nothing for it.' +
  ' It acts on exactly the messages named, not their conversations. ' + SEEN_AGGREGATE_DESC +
  ' A message also in Scheduled may come back as a failure.';

// The five bulk tools whose ids go straight to one Email/set. bulk_remove_labels also writes one,
// but reads each message's filing first and can refuse the batch before writing; its own sentence says so.
const BULK_PARTIAL_FAILURE_DESC =
  'If the server rejects some ids, the call fails saying how many succeeded and why the rest failed, and the ones updated stay updated; if it rejects the whole write, it fails with the server\'s error and nothing changes.';

const TARGET_MAILBOX_PARAM_DESC = 'Destination mailbox. ' + MAILBOX_REF_FORMS;

// The membership-replacement warning shared by move_email and bulk_move.
//
// NOT an inventory of what writes mailboxIds whole-value: delete_email and bulk_delete do
// too (#123). This is the warning for the two tools where the caller NAMES a destination
// and an additive alternative exists, which is what makes it actionable. archive_email and
// send_draft's file-into-Sent both PATCH membership, so neither belongs here. The additive tool
// is a parameter because a bulk caller sent to the single-email tool would find it rejects
// their `emailIds`.
const membershipReplaceDesc = (additiveTool: 'add_labels' | 'bulk_add_labels') =>
  'This replaces the whole mailbox membership, removing every other label and folder. ' +
  `To keep them, use ${additiveTool} (it takes the Inbox and your own labels only), or archive_email to archive, which drops only the Inbox.`;

// Shared by delete_email and bulk_delete (#123).
const TRASH_REPLACES_MEMBERSHIP_DESC =
  ' This replaces the whole mailbox membership with Trash, so other labels are dropped and the Trash copy does not show what they were.';

export const EMAIL_CHANGE_TOOLS = [
      {
        name: 'mark_email_read',
        description: 'Mark one email read or unread (its $seen keyword); nothing else changes, and the rest of its conversation is not touched. Returns a one-line confirmation, or an error if the server does not update it. For several messages use bulk_mark_read.',
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'ID of the email to mark',
            },
            read: {
              type: ['boolean', 'string'],
              description: lenientBool('true to mark as read, false to mark as unread'),
              default: true,
            },
          },
          required: ['emailId'],
        },
      },
      {
        name: 'pin_email',
        description: 'Pin or unpin one email (its $flagged keyword); nothing else changes, and the rest of its conversation is not touched. Returns a one-line confirmation, or an error if the server does not update it. For several messages use bulk_pin.',
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'ID of the email to pin/unpin',
            },
            pinned: {
              type: ['boolean', 'string'],
              description: lenientBool('true to pin, false to unpin'),
              default: true,
            },
          },
          required: ['emailId'],
        },
      },
      {
        name: 'set_email_memo',
        description:
          'Set, replace or clear the Fastmail memo on one message, the private note Fastmail\'s apps show on it: non-blank text sets it, replacing any memo, and blank text clears it.' +
          ' It is written as Fastmail\'s web client writes one: a message in the Memos mailbox linked to this exact copy, with $hasmemo set on the message. A replace writes the new memo before removing the old, and only memos linked to this copy are removed; another copy keeps its own.' +
          ' Refused, with nothing written: a draft (an edit gives it a new Message-ID, cutting the memo loose), a message with no Message-ID, a memo itself, a set with no Memos mailbox, text with no visible characters, any write when the current memo cannot be looked up, and any write whose current memo cannot be echoed exactly (filed in another mailbox too, not one text/plain part, truncated, badly encoded, or its text left out).' +
          ' Returns { memoId } for a set, plus previousMemos, the text of every memo removed, when it replaced one. A clear returns { previousMemos }, { noMemoFound: true } when the message was marked but no memo was found (the mark is removed), or { unchanged: true }. failed says which part of a write did not go through and what was left; possiblyRemovedMemos holds the text of memos whose removal got no usable answer. Nothing is retried.' +
          ' Memo messages still appear in list, search and thread results. A memo the server filed in another thread is not found: a set then leaves two memos, and a clear leaves that one.',
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'ID of the email the memo is on',
            },
            text: {
              type: 'string',
              description: 'The memo as plain text; "" or only whitespace clears it',
            },
          },
          required: ['emailId', 'text'],
        },
      },
      {
        name: 'delete_email',
        description: 'Delete an email by moving it to Trash.' + TRASH_REPLACES_MEMBERSHIP_DESC + ' ' + SEEN_AGGREGATE_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'ID of the email to delete',
            },
          },
          required: ['emailId'],
        },
      },
      {
        name: 'move_email',
        description: 'Move an email to another mailbox. ' + membershipReplaceDesc('add_labels') + ' ' + SEEN_AGGREGATE_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'ID of the email to move',
            },
            targetMailbox: {
              type: 'string',
              description: TARGET_MAILBOX_PARAM_DESC,
            },
          },
          required: ['emailId', 'targetMailbox'],
        },
      },
      {
        name: 'archive_email',
        description:
          'Archive emails the way the Fastmail client does: remove each from the Inbox and keep its other labels, adding the Archive folder (found by role, not name) only when the message would otherwise be filed nowhere. ' +
          'It acts on exactly the ids given: to archive a conversation, pass every message id in it (get_thread lists them). ' +
          'A message already out of the Inbox is left untouched, which counts as success. One out of the Inbox and in Trash, Spam, Drafts, Scheduled, Sent or Snoozed is refused, saying why; one still in the Inbox is archived even if it is also in one of those, though a message also in Scheduled may come back as failed. ' +
          'Returns `{ counts, results }` beside a summary: each distinct id is movedToArchive, removedFromInbox, notInInbox, refused, notFound or failed. ' +
          'Each entry\'s mailboxes/roles are the filing after the write for the two writing outcomes and as read otherwise; read roles for "archive", not the outcome name, to tell whether it is in Archive. Both are absent on notFound and on a failed entry whose filing could not be read; roles is absent when no mailbox it is in has a role, and unresolvedMailboxIds lists ids that could not be named, whose roles are unknown. ' +
          'A per-message problem never throws. An account-wide problem found before writing throws an error saying "Nothing was archived."; if the write itself fails, the outcome is unknown, so re-read the messages. ' +
          SEEN_AGGREGATE_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            emailIds: {
              // Declared array-OR-string so a validating client cannot reject the
              // stringified form before the lenient coercion runs (#98).
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'Message ids (not thread ids) to archive; duplicates are collapsed.' + LENIENT_LIST_DESC,
            },
          },
          required: ['emailIds'],
        },
      },
      {
        name: 'add_labels',
        description: 'Add labels (mailboxes) to an email, keeping the ones it has.' + LABEL_NAMESPACE_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'ID of the email to add labels to',
            },
            mailboxes: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: labelMailboxesDesc('add'),
            },
          },
          required: ['emailId', 'mailboxes'],
        },
      },
      {
        name: 'remove_labels',
        description: 'Remove labels (mailboxes) from an email.' + LABEL_NAMESPACE_DESC + LABEL_REMOVAL_RESCUE_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'ID of the email to remove labels from',
            },
            mailboxes: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: labelMailboxesDesc('remove'),
            },
          },
          required: ['emailId', 'mailboxes'],
        },
      },
];

export const BULK_EMAIL_TOOLS = [
      {
        name: 'bulk_mark_read',
        description: 'Mark several emails read or unread in one write (their $seen keyword); nothing else changes, and only the ids given, not their conversations. ' + BULK_PARTIAL_FAILURE_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            emailIds: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'Array of email IDs to mark. Duplicates are collapsed.' + LENIENT_LIST_DESC,
            },
            read: {
              type: ['boolean', 'string'],
              description: lenientBool('true to mark as read, false as unread'),
              default: true,
            },
          },
          required: ['emailIds'],
        },
      },
      {
        name: 'bulk_pin',
        description: 'Pin or unpin several emails in one write (their $flagged keyword); nothing else changes, and only the ids given, not their conversations. ' + BULK_PARTIAL_FAILURE_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            emailIds: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'Array of email IDs to pin/unpin. Duplicates are collapsed.' + LENIENT_LIST_DESC,
            },
            pinned: {
              type: ['boolean', 'string'],
              description: lenientBool('true to pin, false to unpin'),
              default: true,
            },
          },
          required: ['emailIds'],
        },
      },
      {
        name: 'bulk_move',
        description: 'Move several emails to a mailbox. ' + membershipReplaceDesc('bulk_add_labels') + ' ' + SEEN_AGGREGATE_DESC + ' ' + BULK_PARTIAL_FAILURE_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            emailIds: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'Array of email IDs to move. Duplicates are collapsed.' + LENIENT_LIST_DESC,
            },
            targetMailbox: {
              type: 'string',
              description: TARGET_MAILBOX_PARAM_DESC,
            },
          },
          required: ['emailIds', 'targetMailbox'],
        },
      },
      {
        name: 'bulk_delete',
        description: 'Delete several emails by moving them to Trash.' + TRASH_REPLACES_MEMBERSHIP_DESC + ' ' + SEEN_AGGREGATE_DESC + ' ' + BULK_PARTIAL_FAILURE_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            emailIds: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'Array of email IDs to delete. Duplicates are collapsed.' + LENIENT_LIST_DESC,
            },
          },
          required: ['emailIds'],
        },
      },
      {
        name: 'bulk_add_labels',
        description: 'Add labels (mailboxes) to several emails, keeping the ones they have.' + LABEL_NAMESPACE_DESC + ' ' + BULK_PARTIAL_FAILURE_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            emailIds: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'Array of email IDs to add labels to. Duplicates are collapsed.' + LENIENT_LIST_DESC,
            },
            mailboxes: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: labelMailboxesDesc('add'),
            },
          },
          required: ['emailIds', 'mailboxes'],
        },
      },
      {
        name: 'bulk_remove_labels',
        description: 'Remove labels (mailboxes) from several emails.' + LABEL_NAMESPACE_DESC + LABEL_REMOVAL_RESCUE_DESC + ' The Archive fallback is decided per message, so a batch can archive some and only unlabel others. An unknown email id or a per-message server failure does not stop the batch: the rest is written, and the error names the failures, how many were written, any message filed in Archive, and how many carried none of these labels.',
        inputSchema: {
          type: 'object',
          properties: {
            emailIds: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'Array of email IDs to remove labels from. Duplicates are collapsed.' + LENIENT_LIST_DESC,
            },
            mailboxes: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: labelMailboxesDesc('remove'),
            },
          },
          required: ['emailIds', 'mailboxes'],
        },
      },
];
