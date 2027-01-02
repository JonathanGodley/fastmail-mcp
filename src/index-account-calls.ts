import type { CallToolResult } from '@modelcontextprotocol/sdk/types.js';
import { simplifyIdentity } from './response-formatters.js';
import { coerceBool, toolJson, clampLimit } from './coerce.js';
import { runBulkReadTest } from './bulk-test-handler.js';
import { initializeClient, initializeCalDAVClient } from './index-clients.js';

export async function callAccountTool(
  name: string, args: Record<string, unknown>,
): Promise<CallToolResult | undefined> {
  switch (name) {
    case 'list_identities': {
      // Same coercion as listEmailsTool - see there for why `!!` was wrong.
      const raw = coerceBool((args as any).raw, 'raw') ?? false;
      const verbose = coerceBool((args as any).verbose, 'verbose') ?? false;
      const client = initializeClient();
      const identities = await client.getIdentities();
      const output = raw ? identities : identities.map(i => simplifyIdentity(i, { verbose }));
      return {
        content: [
          {
            type: 'text',
            text: toolJson(output),
          },
        ],
      };
    }

    case 'get_account_summary': {
      const client = initializeClient();
      const summary = await client.getAccountSummary();
      return {
        content: [
          {
            type: 'text',
            text: toolJson(summary),
          },
        ],
      };
    }

    case 'check_function_availability': {
      const client = initializeClient();
      const session = await client.getSession();

      // Every calendar tool runs over CalDAV, so availability is CalDAV configuration
      // alone, never the JMAP calendar capability.
      const caldavConfigured = initializeCalDAVClient() !== null;
      const calendarAvailable = caldavConfigured;
      const calendarNote = caldavConfigured
        ? 'Calendar is available via CalDAV'
        : 'Calendar access not available - set FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD (a Fastmail app password) in the environment or in ~/.fastmail-mcp/.env';

      // Contacts need BOTH the capability and a contacts primary account: every contacts
      // method addresses that account and throws when the session reports none.
      const contactsCapability = !!session.capabilities['urn:ietf:params:jmap:contacts'];
      const contactsAccount = !!session.primaryAccounts?.['urn:ietf:params:jmap:contacts'];
      const contactsAvailable = contactsCapability && contactsAccount;

      const availability = {
        email: {
          available: true,
          functions: [
            'list_mailboxes', 'create_mailbox', 'delete_mailbox', 'list_emails', 'get_email', 'draft_email', 'edit_draft', 'send_draft', 'search_emails',
            'mark_email_read', 'pin_email', 'set_email_memo', 'delete_email', 'move_email', 'archive_email',
            'get_email_attachments', 'download_attachment', 'get_thread',
            'get_mailbox_stats', 'get_account_summary', 'bulk_mark_read', 'bulk_pin', 'bulk_move', 'bulk_delete',
            'add_labels', 'remove_labels', 'bulk_add_labels', 'bulk_remove_labels',
            'test_bulk_operations', 'check_function_availability'
          ]
        },
        identity: {
          available: true,
          functions: ['list_identities']
        },
        contacts: {
          available: contactsAvailable,
          functions: ['list_contacts', 'get_contact', 'search_contacts', 'create_contact', 'update_contact', 'delete_contact'],
          note: contactsAvailable
            // A read-only contacts token looks identical here, so the write caveat is stated.
            ? 'Contacts are available. Read access is confirmed by this session; whether create_contact/update_contact/delete_contact can write is not — a read-only contacts token reports exactly the same capability and only refuses when a write is attempted. If a write comes back forbidden, re-issue the API token with read-write contacts access.'
            : contactsCapability
              ? 'Contacts access not available - this session reports the contacts capability but no primary account for it, so there is no account for contacts operations to address'
              : 'Contacts access not available - may require enabling in Fastmail account settings',
          enablementGuide: contactsAvailable ? null : {
            steps: [
              '1. Log into Fastmail web interface',
              '2. Go to Settings → Privacy & Security, and in the "Connected apps & API tokens" section click "Manage API tokens"',
              '3. Check if contacts scope is enabled for your API token',
              '4. If it is not, click "New API token" and create one with contacts access (read-write, to use create_contact/update_contact/delete_contact)'
            ],
            documentation: 'https://www.fastmail.com/help/technical/jmap-api.html'
          }
        },
        calendar: {
          available: calendarAvailable,
          functions: ['list_calendars', 'list_calendar_events', 'get_calendar_event', 'create_calendar_event', 'update_calendar_event', 'delete_calendar_event', 'respond_to_calendar_event'],
          note: calendarNote,
          enablementGuide: calendarAvailable ? null : {
            steps: [
              '1. Log into Fastmail web interface',
              '2. Go to Settings → Privacy & Security, and in the "Connected apps & API tokens" section click "Manage app passwords and access"',
              '3. Create an app password with calendar (CalDAV) access',
              '4. Set FASTMAIL_CALDAV_USERNAME (your Fastmail address) and FASTMAIL_CALDAV_PASSWORD (that app password) in the environment or in ~/.fastmail-mcp/.env, then restart the server'
            ],
            documentation: 'https://www.fastmail.com/help/technical/servernamesandports.html'
          }
        },
        tasks: {
          available: calendarAvailable,
          functions: ['list_task_lists', 'create_task_list', 'list_tasks', 'create_task', 'update_task', 'complete_task', 'delete_task'],
          note: calendarAvailable ? 'Tasks are available via CalDAV' : 'Tasks need the same CalDAV setup as the calendar: follow the calendar enablementGuide',
        },
        capabilities: Object.keys(session.capabilities)
      };
      
      return {
        content: [
          {
            type: 'text',
            text: toolJson(availability),
          },
        ],
      };
    }

    case 'test_bulk_operations': {
      const { limit } = args as any;
      // Defaults to dry-run, the non-acting direction.
      const dryRun = coerceBool((args as any).dryRun, 'dryRun') ?? true;
      const client = initializeClient();

      // clampLimit IS the bound on this path: a non-numeric limit would otherwise reach
      // JMAP as NaN, serialised as `"limit": null`, an unbounded metadata dump.
      //
      // `mailbox: 'inbox'` stays explicit: an all-mail read would hand this diagnostic
      // drafts and sent copies to write to.
      const testLimit = clampLimit(limit, 3, 10);
      const { items: emails } = await client.getEmails({ limit: testLimit, mailbox: 'inbox' });

      if (emails.length === 0) {
        return {
          content: [
            {
              type: 'text',
              text: 'No emails found for bulk operation testing. Try sending yourself a test email first.',
            },
          ],
        };
      }
      
      const text = await runBulkReadTest(emails.slice(0, testLimit), dryRun, client);
      return { content: [{ type: 'text', text }] };
    }
  }
}
