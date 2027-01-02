import { MAILBOX_REF_FORMS, lenientBool } from './index-shared-descriptions.js';

const STATS_MAILBOX_PARAM_DESC =
  'Mailbox to report on; omit it for every mailbox. ' + MAILBOX_REF_FORMS;

const LIST_PARENT_PARAM_DESC =
  'List only the direct children of this mailbox, not grandchildren; omit it for every mailbox. Not with topLevelOnly. ' + MAILBOX_REF_FORMS;

const CREATE_PARENT_PARAM_DESC =
  'Mailbox to nest the new one under; omit it for the top level. ' + MAILBOX_REF_FORMS;

const DELETE_MAILBOX_PARAM_DESC =
  'The mailbox to delete. ' + MAILBOX_REF_FORMS;

export const MAILBOX_TOOLS = [
      {
        name: 'list_mailboxes',
        // No `properties` projection parameter, deliberately (upstream has one): a narrowed
        // set that dropped id/name/role/parentId would silently break the path column and
        // every path-form lookup. A large-account trim would be a feature to design.
        description: 'List the mailboxes, each with name, path, role and counts. `path` is the "/"-separated location from the top (e.g. Archive/2026/Receipts), which any mailbox parameter accepts. raw=true output has no path.',
        inputSchema: {
          type: 'object',
          properties: {
            parent: {
              type: 'string',
              description: LIST_PARENT_PARAM_DESC,
            },
            topLevelOnly: {
              type: ['boolean', 'string'],
              description: lenientBool('List only the mailboxes with no parent, so not the Inbox\'s children (parent:"inbox" lists those). Not with parent.'),
            },
            verbose: {
              type: ['boolean', 'string'],
              description: lenientBool('Add the other JMAP mailbox fields (sortOrder, isSubscribed, myRights...).'),
            },
            raw: {
              type: ['boolean', 'string'],
              description: lenientBool('Return original JMAP response instead of simplified format'),
            },
          },
        },
      },
      {
        name: 'create_mailbox',
        description: 'Create a mailbox (a Fastmail folder, which is also what a label is). Returns it with its name, path, role and counts, ready to use as a destination or label.',
        inputSchema: {
          type: 'object',
          properties: {
            name: {
              type: 'string',
              description: 'A single leaf name such as "Receipts", without "/"; nest it with parent.',
            },
            parent: {
              type: 'string',
              description: CREATE_PARENT_PARAM_DESC,
            },
            verbose: {
              type: ['boolean', 'string'],
              description: lenientBool('Add the other JMAP mailbox fields (sortOrder, isSubscribed, myRights...).'),
            },
            raw: {
              type: ['boolean', 'string'],
              description: lenientBool('Return original JMAP response instead of simplified format'),
            },
          },
          required: ['name'],
        },
      },
      {
        name: 'delete_mailbox',
        description:
          'Delete one empty mailbox (a folder or label) with no children and no role; mail is never deleted. Returns {deleted, deletedMailbox}: the id and the JMAP mailbox as it was. ' +
          'Refused, saying why: a role mailbox, one the account may not delete, one holding mail or with children, and a reference that is one mailbox\'s id and another\'s name, role or path. ' +
          'create_mailbox with the echo\'s name and its parentId as parent rebuilds the name and place only: a new id, and no sortOrder, isSubscribed, per-folder settings or references by id. ' +
          'If the mailboxes changed since the tool read them (new mail arriving counts), nothing is deleted; retry. A warning says so if the server destroyed the mailbox while it held mail or had a role.',
        inputSchema: {
          type: 'object',
          properties: {
            mailbox: {
              type: 'string',
              description: DELETE_MAILBOX_PARAM_DESC,
            },
          },
          required: ['mailbox'],
        },
      },
];

export const MAILBOX_STATS_TOOLS = [
      {
        name: 'get_mailbox_stats',
        description: 'Get a mailbox\'s id, name, role and its total and unread email and thread counts, or every mailbox\'s when none is named.',
        inputSchema: {
          type: 'object',
          properties: {
            mailbox: {
              type: 'string',
              description: STATS_MAILBOX_PARAM_DESC,
            },
          },
        },
      },
];
