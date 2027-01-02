import type { CallToolResult } from '@modelcontextprotocol/sdk/types.js';
import { clampLimit } from './coerce.js';
import { listContactsTool, getContactTool, searchContactsTool, createContactTool, updateContactTool, deleteContactTool } from './contacts-handler.js';
import { initializeContactsCalendarClient } from './index-clients.js';

export async function callContactTool(
  name: string, args: Record<string, unknown>,
): Promise<CallToolResult | undefined> {
  switch (name) {
    // Orchestration for every contacts tool lives in src/contacts-handler.ts.
    case 'list_contacts':
      return { content: await listContactsTool(args, clampLimit((args as any).limit, 20, 100), initializeContactsCalendarClient()) };

    case 'get_contact': {
      return { content: await getContactTool(args, initializeContactsCalendarClient()) };
    }

    case 'search_contacts':
      return { content: await searchContactsTool(args, clampLimit((args as any).limit, 20, 100), initializeContactsCalendarClient()) };

    case 'create_contact':
      return { content: await createContactTool(args, initializeContactsCalendarClient()) };

    case 'update_contact':
      return { content: await updateContactTool(args, initializeContactsCalendarClient()) };

    case 'delete_contact':
      return { content: await deleteContactTool(args, initializeContactsCalendarClient()) };
  }
}
