import { SIGNATURE_IS_SIGN_OFF_DESC, lenientBool } from './index-shared-descriptions.js';

export const IDENTITY_TOOLS = [
      {
        name: 'list_identities',
        description: "List the sending identities: name, email, replyTo, and the configured signature as textSignature/htmlSignature when it has one (a blank one is omitted). replyTo, and verbose's bcc, are arrays of {name, email}. An identity's email may be a wildcard pattern (\"*@example.com\"): it verifies and signs any address in that domain, but the pattern itself is refused as a from value; pass a concrete address in its domain. The signature is never added for you: put {{signature}} where the message ends in a draft_email body (or an edit_draft body with expandSignature:true), or write it in yourself. " + SIGNATURE_IS_SIGN_OFF_DESC + " raw=true returns the JMAP identities.",
        inputSchema: {
          type: 'object',
          properties: {
            verbose: {
              type: ['boolean', 'string'],
              description: lenientBool('Include every property the server returns for each identity, as sent (on Fastmail, SMTP settings and verification state among them).'),
            },
            raw: {
              type: ['boolean', 'string'],
              description: lenientBool('Return original JMAP response instead of simplified format'),
            },
          },
        },
      },
];

export const ACCOUNT_SUMMARY_TOOLS = [
      {
        name: 'get_account_summary',
        description: 'Get an account summary: mailbox and identity counts, and each mailbox\'s totalEmails/unreadEmails. The top-level totalEmails, unreadEmails, totalThreads and unreadThreads add up every mailbox\'s own counts, Trash and Spam included, so a message in several mailboxes counts once per mailbox: they are not distinct message or thread counts.',
        inputSchema: {
          type: 'object',
          properties: {},
        },
      },
];

export const DIAGNOSTIC_TOOLS = [
      {
        name: 'check_function_availability',
        description: 'Check which functions this account can use. Calendar is reported available only when CalDAV credentials are configured; contacts only when the session has the JMAP contacts capability and a primary account for it.',
        inputSchema: {
          type: 'object',
          properties: {},
        },
      },
      {
        name: 'test_bulk_operations',
        description: 'Test bulk_mark_read on up to 10 recent Inbox messages. The default dry run writes nothing and lists them with their read state. dryRun:false writes to those real messages: it marks them all read, then marks unread again the ones that were unread, so each ends as it was; one whose read state was not reported is left out and listed as excluded. If the second step fails, some can be left read; the result reports each step. receivedAt and each step\'s timestamp are in the configured zone with their offset.',
        inputSchema: {
          type: 'object',
          properties: {
            dryRun: {
              type: ['boolean', 'string'],
              description: lenientBool('true (the default) only shows what would be done.'),
              default: true,
            },
            limit: {
              type: ['number', 'string'],
              description: 'Number of emails to test with (default: 3, max: 10)',
              default: 3,
            },
          },
        },
      },
];
