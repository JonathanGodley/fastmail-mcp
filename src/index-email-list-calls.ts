import type { CallToolResult } from '@modelcontextprotocol/sdk/types.js';
import type { JmapClient } from './jmap-client.js';
import { clampLimit } from './coerce.js';
import { listEmailsTool, searchEmailsTool } from './email-list-handler.js';

export async function callEmailListTool(
  name: string, args: Record<string, unknown>, client: JmapClient,
): Promise<CallToolResult | undefined> {
  switch (name) {
    case 'list_emails':
      return { content: await listEmailsTool(args, clampLimit((args as any).limit, 20, 100), client) };

    case 'search_emails':
      return { content: await searchEmailsTool(args, clampLimit((args as any).limit, 20, 100), client) };
  }
}
