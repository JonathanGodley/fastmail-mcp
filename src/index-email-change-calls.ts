import type { CallToolResult } from '@modelcontextprotocol/sdk/types.js';
import { McpError, ErrorCode } from '@modelcontextprotocol/sdk/types.js';
import { formatArchiveResult, formatLabelRemoval, formatBulkEmailResult } from './response-formatters.js';
import { coerceBool, coerceStringArrayStrict, redactedJson } from './coerce.js';
import { setEmailMemo } from './memo.js';
import { initializeClient } from './index-clients.js';

export async function callEmailChangeTool(
  name: string, args: Record<string, unknown>,
): Promise<CallToolResult | undefined> {
  switch (name) {
    case 'set_email_memo':
      return { content: await setEmailMemo(args, initializeClient()) };

    case 'mark_email_read': {
      const { emailId } = args as any;
      const read = coerceBool((args as any).read, 'read') ?? true;
      if (!emailId) {
        throw new McpError(ErrorCode.InvalidParams, 'emailId is required');
      }
      const client = initializeClient();
      await client.markEmailRead(emailId, read);
      return {
        content: [
          {
            type: 'text',
            text: `Email ${read ? 'marked as read' : 'marked as unread'} successfully`,
          },
        ],
      };
    }

    case 'pin_email': {
      const { emailId } = args as any;
      const pinned = coerceBool((args as any).pinned, 'pinned') ?? true;
      if (!emailId) {
        throw new McpError(ErrorCode.InvalidParams, 'emailId is required');
      }
      const client = initializeClient();
      await client.pinEmail(emailId, pinned);
      return {
        content: [
          {
            type: 'text',
            text: `Email ${pinned ? 'pinned' : 'unpinned'} successfully`,
          },
        ],
      };
    }

    case 'delete_email': {
      const { emailId } = args as any;
      if (!emailId) {
        throw new McpError(ErrorCode.InvalidParams, 'emailId is required');
      }
      const client = initializeClient();
      await client.deleteEmail(emailId);
      return {
        content: [
          {
            type: 'text',
            text: 'Email deleted successfully (moved to trash)',
          },
        ],
      };
    }

    case 'move_email': {
      const { emailId, targetMailbox } = args as any;
      if (!emailId || !targetMailbox) {
        throw new McpError(ErrorCode.InvalidParams, 'emailId and targetMailbox are required');
      }
      const client = initializeClient();
      await client.moveEmail(emailId, targetMailbox);
      return {
        content: [
          {
            type: 'text',
            text: 'Email moved successfully',
          },
        ],
      };
    }

    case 'archive_email': {
      const emailIds = coerceStringArrayStrict((args as any).emailIds, 'emailIds');
      if (!emailIds || emailIds.length === 0) {
        throw new McpError(ErrorCode.InvalidParams, 'emailIds array is required and must not be empty');
      }
      const client = initializeClient();
      const result = await client.archiveEmails(emailIds);
      return {
        content: [
          { type: 'text', text: formatArchiveResult(result) },
          // The whole result as its own parseable item. `counts` rides along because the
          // description promises counts that sum to the distinct id count, and the prose
          // omits empty buckets.
          //
          // Redacted here because this path RETURNS rather than throws, so the CallTool
          // catch never sees it. Redaction is ALL it gets, deliberately: unlike the prose it
          // is not passed through describePart (a bidi override survives JSON quoting),
          // because it is DATA and rewriting names would corrupt the values it conveys.
          // redactedJson, NOT redactSecrets(JSON.stringify(...)): in a finished document an
          // escaped secret no longer matches. See coerce.ts.
          { type: 'text', text: redactedJson({ counts: result.counts, results: result.results }) },
        ],
      };
    }

    case 'add_labels': {
      const { emailId } = args as any;
      const mailboxIds = coerceStringArrayStrict((args as any).mailboxes, 'mailboxes');
      if (!emailId) {
        throw new McpError(ErrorCode.InvalidParams, 'emailId is required');
      }
      if (!mailboxIds || mailboxIds.length === 0) {
        throw new McpError(ErrorCode.InvalidParams, 'mailboxes array is required and must not be empty');
      }
      const client = initializeClient();
      await client.addLabels(emailId, mailboxIds);
      return {
        content: [
          {
            type: 'text',
            text: `Labels added successfully to email`,
          },
        ],
      };
    }

    case 'remove_labels': {
      const { emailId } = args as any;
      const mailboxIds = coerceStringArrayStrict((args as any).mailboxes, 'mailboxes');
      if (!emailId) {
        throw new McpError(ErrorCode.InvalidParams, 'emailId is required');
      }
      if (!mailboxIds || mailboxIds.length === 0) {
        throw new McpError(ErrorCode.InvalidParams, 'mailboxes array is required and must not be empty');
      }
      const client = initializeClient();
      const { rescued, unchangedCount } = await client.removeLabels(emailId, mailboxIds);
      return {
        content: [
          {
            type: 'text',
            text: formatLabelRemoval(rescued, 1, unchangedCount),
          },
        ],
      };
    }

    case 'bulk_mark_read': {
      const read = coerceBool((args as any).read, 'read') ?? true;
      const emailIds = coerceStringArrayStrict((args as any).emailIds, 'emailIds');
      if (!emailIds || emailIds.length === 0) {
        throw new McpError(ErrorCode.InvalidParams, 'emailIds array is required and must not be empty');
      }
      const client = initializeClient();
      await client.bulkMarkRead(emailIds, read);
      return {
        content: [
          {
            type: 'text',
            text: formatBulkEmailResult({ verb: 'markRead', read }, emailIds),
          },
        ],
      };
    }

    case 'bulk_pin': {
      const pinned = coerceBool((args as any).pinned, 'pinned') ?? true;
      const emailIds = coerceStringArrayStrict((args as any).emailIds, 'emailIds');
      if (!emailIds || emailIds.length === 0) {
        throw new McpError(ErrorCode.InvalidParams, 'emailIds array is required and must not be empty');
      }
      const client = initializeClient();
      await client.bulkPinEmails(emailIds, pinned);
      return {
        content: [
          {
            type: 'text',
            text: formatBulkEmailResult({ verb: 'pin', pinned }, emailIds),
          },
        ],
      };
    }

    case 'bulk_move': {
      const { targetMailbox } = args as any;
      const emailIds = coerceStringArrayStrict((args as any).emailIds, 'emailIds');
      if (!emailIds || emailIds.length === 0) {
        throw new McpError(ErrorCode.InvalidParams, 'emailIds array is required and must not be empty');
      }
      if (!targetMailbox) {
        throw new McpError(ErrorCode.InvalidParams, 'targetMailbox is required');
      }
      const client = initializeClient();
      await client.bulkMove(emailIds, targetMailbox);
      return {
        content: [
          {
            type: 'text',
            text: formatBulkEmailResult({ verb: 'move' }, emailIds),
          },
        ],
      };
    }

    case 'bulk_delete': {
      const emailIds = coerceStringArrayStrict((args as any).emailIds, 'emailIds');
      if (!emailIds || emailIds.length === 0) {
        throw new McpError(ErrorCode.InvalidParams, 'emailIds array is required and must not be empty');
      }
      const client = initializeClient();
      await client.bulkDelete(emailIds);
      return {
        content: [
          {
            type: 'text',
            text: formatBulkEmailResult({ verb: 'delete' }, emailIds),
          },
        ],
      };
    }

    case 'bulk_add_labels': {
      const emailIds = coerceStringArrayStrict((args as any).emailIds, 'emailIds');
      const mailboxIds = coerceStringArrayStrict((args as any).mailboxes, 'mailboxes');
      if (!emailIds || emailIds.length === 0) {
        throw new McpError(ErrorCode.InvalidParams, 'emailIds array is required and must not be empty');
      }
      if (!mailboxIds || mailboxIds.length === 0) {
        throw new McpError(ErrorCode.InvalidParams, 'mailboxes array is required and must not be empty');
      }
      const client = initializeClient();
      await client.bulkAddLabels(emailIds, mailboxIds);
      return {
        content: [
          {
            type: 'text',
            text: formatBulkEmailResult({ verb: 'addLabels' }, emailIds),
          },
        ],
      };
    }

    case 'bulk_remove_labels': {
      const emailIds = coerceStringArrayStrict((args as any).emailIds, 'emailIds');
      const mailboxIds = coerceStringArrayStrict((args as any).mailboxes, 'mailboxes');
      if (!emailIds || emailIds.length === 0) {
        throw new McpError(ErrorCode.InvalidParams, 'emailIds array is required and must not be empty');
      }
      if (!mailboxIds || mailboxIds.length === 0) {
        throw new McpError(ErrorCode.InvalidParams, 'mailboxes array is required and must not be empty');
      }
      const client = initializeClient();
      const { rescued, unchangedCount } = await client.bulkRemoveLabels(emailIds, mailboxIds);
      return {
        content: [
          {
            type: 'text',
            text: formatLabelRemoval(rescued, emailIds, unchangedCount),
          },
        ],
      };
    }
  }
}
