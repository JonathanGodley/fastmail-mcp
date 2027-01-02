import type { CallToolResult } from '@modelcontextprotocol/sdk/types.js';
import type { JmapClient } from './jmap-client.js';
import { McpError, ErrorCode } from '@modelcontextprotocol/sdk/types.js';
import { buildAttachmentListContent, formatSavedAttachment } from './response-formatters.js';
import { coerceBool, PathAccessError, redactSecrets, InvalidInputError } from './coerce.js';
import { readThread } from './thread-handler.js';
import { getEmailTool } from './email-get-handler.js';
import { getDownloadDir } from './index-env.js';
import { initializeClient } from './index-clients.js';

export async function callEmailMessageTool(
  name: string, args: Record<string, unknown>, client: JmapClient,
): Promise<CallToolResult | undefined> {
  switch (name) {
    case 'get_email':
      return { content: await getEmailTool(args, client) };

    case 'get_email_attachments': {
      const { emailId } = args as any;
      if (!emailId) {
        throw new McpError(ErrorCode.InvalidParams, 'emailId is required');
      }
      // Same coercion as listEmailsTool.
      const raw = coerceBool((args as any).raw, 'raw') ?? false;
      const client = initializeClient();
      const result = await client.getEmailAttachments(emailId);
      return { content: buildAttachmentListContent(result, raw) };
    }

    case 'download_attachment': {
      const { emailId, attachmentId, path } = args as any;
      if (!emailId || !attachmentId) {
        throw new McpError(ErrorCode.InvalidParams, 'emailId and attachmentId are required');
      }
      const client = initializeClient();
      try {
        if (path) {
          const result = await client.downloadAttachmentToFile(emailId, attachmentId, path, getDownloadDir());
          return {
            content: [
              {
                type: 'text',
                text: formatSavedAttachment(result),
              },
            ],
          };
        } else {
          const downloadUrl = await client.downloadAttachment(emailId, attachmentId);
          return {
            content: [
              {
                type: 'text',
                text: `Download URL: ${downloadUrl}`,
              },
            ],
          };
        }
      } catch (error) {
        // Path-confinement rejections go out as InvalidParams so the caller sees why.
        // Redacted here because this branch short-circuits the top-level catch.
        if (error instanceof PathAccessError) {
          throw new McpError(ErrorCode.InvalidParams, redactSecrets(error.message));
        }
        throw error;
      }
    }

    case 'get_thread': {
      const { threadId } = args as any;
      if (!threadId) {
        throw new McpError(ErrorCode.InvalidParams, 'threadId is required');
      }
      const client = initializeClient();
      try {
        const text = await readThread(args, client);
        return {
          content: [
            {
              type: 'text',
              text,
            },
          ],
        };
      } catch (error) {
        // Re-raise the tagged caller-input errors BARE so the top-level catch maps them to
        // InvalidParams (a not-found threadId is InvalidInputError); otherwise this catch
        // would collapse them to InternalError. Everything else is redacted here.
        // PathAccessError is re-raised for parity with download_attachment although
        // get_thread has no path input today, so that check is not dead code to delete.
        if (error instanceof PathAccessError || error instanceof InvalidInputError) {
          throw error;
        }
        throw new McpError(ErrorCode.InternalError, `Thread access failed: ${redactSecrets(error instanceof Error ? error.message : String(error))}`);
      }
    }
  }
}
