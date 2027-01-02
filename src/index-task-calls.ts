import type { CallToolResult } from '@modelcontextprotocol/sdk/types.js';
import { clampLimit } from './coerce.js';
import { listTaskListsTool, createTaskListTool, listTasksTool, createTaskTool, updateTaskTool, completeTaskTool, deleteTaskTool } from './task-tools.js';
import { requireCalDAVClient } from './index-clients.js';

export async function callTaskTool(
  name: string, args: Record<string, unknown>,
): Promise<CallToolResult | undefined> {
  switch (name) {
    // Orchestration for every task tool lives in src/task-tools.ts.
    case 'list_task_lists':
      return { content: await listTaskListsTool(requireCalDAVClient()) };

    case 'create_task_list':
      return { content: await createTaskListTool(args, requireCalDAVClient()) };

    case 'list_tasks':
      return { content: await listTasksTool(args, clampLimit((args as any).limit, 50, 100), requireCalDAVClient()) };

    case 'create_task':
      return { content: await createTaskTool(args, requireCalDAVClient()) };

    case 'update_task':
      return { content: await updateTaskTool(args, requireCalDAVClient()) };

    case 'complete_task':
      return { content: await completeTaskTool(args, requireCalDAVClient()) };

    case 'delete_task':
      return { content: await deleteTaskTool(args, requireCalDAVClient()) };
  }
}
