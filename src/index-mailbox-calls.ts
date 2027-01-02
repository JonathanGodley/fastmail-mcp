import type { CallToolResult } from '@modelcontextprotocol/sdk/types.js';
import type { JmapClient } from './jmap-client.js';
import { toolJson } from './coerce.js';
import { listMailboxes, createMailbox, deleteMailbox } from './mailbox-handler.js';
import { initializeClient } from './index-clients.js';

export async function callMailboxTool(
  name: string, args: Record<string, unknown>, client: JmapClient,
): Promise<CallToolResult | undefined> {
  switch (name) {
    // Orchestration for the mailbox tools lives in src/mailbox-handler.ts.
    case 'list_mailboxes':
      return { content: await listMailboxes(args, client) };

    case 'create_mailbox':
      return { content: await createMailbox(args, client) };

    case 'delete_mailbox':
      return { content: await deleteMailbox(args, client) };

    case 'get_mailbox_stats': {
      const { mailbox } = args as any;
      const client = initializeClient();
      const stats = await client.getMailboxStats(mailbox);
      return {
        content: [
          {
            type: 'text',
            text: toolJson(stats),
          },
        ],
      };
    }
  }
}
