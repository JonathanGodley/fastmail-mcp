import type { CallToolResult } from '@modelcontextprotocol/sdk/types.js';
import type { JmapClient } from './jmap-client.js';
import { formatDraftEmailResult, formatEditDraftResult, formatSendDraftResult } from './response-formatters.js';
import { composeDraftEmail } from './draft-email-handler.js';
import { sendDraftAndMaintainKeywords } from './send-draft-handler.js';
import { editDraft } from './edit-draft-handler.js';
import { getAttachDir, getAllowBlobAttach } from './index-env.js';

export async function callDraftTool(
  name: string, args: Record<string, unknown>, client: JmapClient,
): Promise<CallToolResult | undefined> {
  switch (name) {
    case 'draft_email': {
      const result = await composeDraftEmail(args, client, getAttachDir(), getAllowBlobAttach());
      return { content: [{ type: 'text', text: formatDraftEmailResult(result) }] };
    }

    case 'edit_draft': {
      const updateResult = await editDraft(args, client, getAttachDir(), getAllowBlobAttach());

      return {
        content: [
          {
            type: 'text',
            text: formatEditDraftResult(updateResult),
          },
        ],
      };
    }

    case 'send_draft': {
      const result = await sendDraftAndMaintainKeywords(args, client);

      return {
        content: [
          {
            type: 'text',
            text: formatSendDraftResult(result),
          },
        ],
      };
    }
  }
}
