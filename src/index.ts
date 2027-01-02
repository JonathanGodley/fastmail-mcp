#!/usr/bin/env node
import './load-env-file.js';
import { Server } from '@modelcontextprotocol/sdk/server/index.js';
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js';
import {
  CallToolRequestSchema,
  ErrorCode,
  ListToolsRequestSchema,
  McpError,
} from '@modelcontextprotocol/sdk/types.js';
import type { CallToolResult } from '@modelcontextprotocol/sdk/types.js';
import type { JmapClient } from './jmap-client.js';
import { SeriesWriteError, seriesWriteErrorResult } from './caldav-record-write.js';
import { setDefaultTimezone } from './email-formatter.js';
import { describeUntrusted, clampLimit, redactSecrets, assertKnownParams, PathAccessError, InvalidInputError, resolveConfiguredTimezone } from './coerce.js';
import { SNOOZE_TOOLS, listSnoozedEmails, snoozeEmail, unsnoozeEmail } from './snooze.js';
import { APPROVAL_PREVIEW_TOOL, approvalPreview, assertPreviewMatches, splitPreview } from './approval-preview.js';
import type { PreviewSources } from './approval-preview.js';
import createDebug from 'debug';
import { findEnvValue, getTimezone } from './index-env.js';
import { initializeClient, initializeSnoozeTransport, initializeContactsCalendarClient, initializeCalDAVClient } from './index-clients.js';
import { MAILBOX_TOOLS, MAILBOX_STATS_TOOLS } from './index-mailbox-tools.js';
import { callMailboxTool } from './index-mailbox-calls.js';
import { LIST_EMAILS_TOOLS, SEARCH_EMAILS_TOOLS } from './index-email-list-tools.js';
import { callEmailListTool } from './index-email-list-calls.js';
import { GET_EMAIL_TOOLS, ATTACHMENT_AND_THREAD_TOOLS } from './index-email-message-tools.js';
import { callEmailMessageTool } from './index-email-message-calls.js';
import { DRAFT_TOOLS } from './index-draft-tools.js';
import { callDraftTool } from './index-draft-calls.js';
import { CONTACT_TOOLS } from './index-contact-tools.js';
import { callContactTool } from './index-contact-calls.js';
import { CALENDAR_TOOLS } from './index-calendar-tools.js';
import { callCalendarTool } from './index-calendar-calls.js';
import { TASK_TOOLS } from './index-task-tools.js';
import { callTaskTool } from './index-task-calls.js';
import { IDENTITY_TOOLS, ACCOUNT_SUMMARY_TOOLS, DIAGNOSTIC_TOOLS } from './index-account-tools.js';
import { callAccountTool } from './index-account-calls.js';
import { EMAIL_CHANGE_TOOLS, BULK_EMAIL_TOOLS } from './index-email-change-tools.js';
import { callEmailChangeTool } from './index-email-change-calls.js';

// Silence tsdav's debug logging. With DEBUG set, tsdav 2.3.1 logs the account name and
// collection URLs straight to stderr (earlier versions logged the whole Basic credential;
// docs/security-model.md has the account), outside this file's redaction boundary.
// Suppressing the namespaces is the only control. Each detail below was established by
// running it; re-establish before changing:
//
//   * The skip is `-tsdav*` with NO colon. `-tsdav:*` matches only colon-prefixed
//     children, so a logger created as bare `tsdav` — or a future `tsdavFoo` — would
//     still log.
//   * Deleting process.env.DEBUG here does NOT work: the `debug` package snapshots the
//     environment once at its own module init, and under ESM the whole import chain
//     (caldav-connection -> tsdav -> debug) evaluates before this module's body runs. This
//     call works instead because each logger's `enabled` getter recomputes from
//     createDebug.namespaces, which enable() rewrites.
//   * Composing with the operator's own DEBUG preserves their logging for every other
//     package; skip entries beat enables, so `DEBUG=*` and `DEBUG=tsdav:*` are both
//     suppressed for tsdav while `other:*` still logs.
//   * Only DEBUG gates the package; NODE_DEBUG is not consulted.
//   * The control is instance-local — it reaches only the `debug` module instance tsdav
//     resolves. package.json therefore depends on `debug` at the exact version tsdav
//     pins, so npm keeps one hoisted copy; a diverging range would let npm nest
//     node_modules/tsdav/node_modules/debug and silently revert this.
createDebug.enable([process.env.DEBUG, '-tsdav*'].filter(Boolean).join(','));

const server = new Server(
  {
    name: 'fastmail-mcp',
    version: '1.13.4-fork.10',
  },
  {
    capabilities: {
      tools: {},
    },
  }
);

// The snooze tools (src/snooze.ts) exist only when this is "1": they run on a web login's
// session cookie, which carries the whole account and lasts only as long as that login.
const SNOOZE_ENABLED = findEnvValue(['FASTMAIL_EXPERIMENTAL_SNOOZE']).value === '1';

type ToolHandler = (name: string, args: Record<string, unknown>, client: JmapClient) => Promise<CallToolResult | undefined>;

// Every tool in the order clients list them, each group with the function that answers its calls.
const TOOL_GROUPS = [
  { tools: MAILBOX_TOOLS, call: callMailboxTool },
  { tools: LIST_EMAILS_TOOLS, call: callEmailListTool },
  { tools: GET_EMAIL_TOOLS, call: callEmailMessageTool },
  { tools: DRAFT_TOOLS, call: callDraftTool },
  { tools: SEARCH_EMAILS_TOOLS, call: callEmailListTool },
  { tools: CONTACT_TOOLS, call: callContactTool },
  { tools: CALENDAR_TOOLS, call: callCalendarTool },
  { tools: TASK_TOOLS, call: callTaskTool },
  { tools: IDENTITY_TOOLS, call: callAccountTool },
  { tools: EMAIL_CHANGE_TOOLS, call: callEmailChangeTool },
  { tools: ATTACHMENT_AND_THREAD_TOOLS, call: callEmailMessageTool },
  { tools: MAILBOX_STATS_TOOLS, call: callMailboxTool },
  { tools: ACCOUNT_SUMMARY_TOOLS, call: callAccountTool },
  { tools: BULK_EMAIL_TOOLS, call: callEmailChangeTool },
  { tools: DIAGNOSTIC_TOOLS, call: callAccountTool },
];

// The tool catalog, at module scope so the CallTool handler can derive each tool's
// declared parameter set for the unknown-parameter guard (#11).
const TOOLS = TOOL_GROUPS.flatMap(group => group.tools);

const TOOL_HANDLERS = new Map<string, ToolHandler>(
  TOOL_GROUPS.flatMap(group => group.tools.map(t => [t.name, group.call] as const))
);

// Per-tool allowed parameter keys + escape hatch, derived once from the same
// inputSchema clients see. Drives the unknown-parameter guard (#11).
const ACTIVE_TOOLS = SNOOZE_ENABLED ? [...TOOLS, ...SNOOZE_TOOLS] : TOOLS;

const TOOL_SCHEMAS = new Map(
  ACTIVE_TOOLS.map(t => [
    t.name,
    {
      keys: new Set(Object.keys((t.inputSchema as any).properties ?? {})),
      additional: (t.inputSchema as any).additionalProperties === true,
    },
  ])
);

const previewCalDAVClient = () => {
  const davClient = initializeCalDAVClient();
  if (!davClient) throw new InvalidInputError('CalDAV not configured.');
  return davClient;
};
const PREVIEW_SOURCES: PreviewSources = {
  mail: initializeClient,
  contacts: initializeContactsCalendarClient,
  calendar: previewCalDAVClient,
  tasks: previewCalDAVClient,
};

server.setRequestHandler(ListToolsRequestSchema, async () => {
  return { tools: ACTIVE_TOOLS };
});

server.setRequestHandler(CallToolRequestSchema, async (request) => {
  // `arguments` is optional in MCP; absent reads as {}, so each handler's own required-parameter
  // check answers rather than a TypeError from destructuring undefined.
  const { name } = request.params;
  const { args, preview } = splitPreview(name, request.params.arguments ?? {});

  try {
    // Called by a client hook, never by the model, so it is left out of the tool list (#265).
    if (name === APPROVAL_PREVIEW_TOOL) {
      return { content: await approvalPreview(args, PREVIEW_SOURCES) };
    }

    // Reject unknown/misspelled parameters before touching credentials, so the
    // error doesn't depend on the client being initialized. Key-strictness only;
    // value coercion (coerceBool/coerceStringArray/...) is unaffected. (#11)
    const schema = TOOL_SCHEMAS.get(name);
    if (schema) assertKnownParams(name, args as any, schema.keys, schema.additional);

    // Before initializeClient: the snooze tools never use the API token.
    if (SNOOZE_ENABLED) {
      switch (name) {
        case 'list_snoozed_emails':
          return { content: await listSnoozedEmails(args, initializeSnoozeTransport(), clampLimit((args as any).limit, 50, 100)) };
        case 'snooze_email':
          return { content: await snoozeEmail(args, initializeSnoozeTransport()) };
        case 'unsnooze_email':
          return { content: await unsnoozeEmail(args, initializeSnoozeTransport()) };
      }
    }

    if (preview) await assertPreviewMatches(name, args, preview, PREVIEW_SOURCES);

    const client = initializeClient();

    const result = await TOOL_HANDLERS.get(name)?.(name, args, client);
    if (!result) {
      throw new McpError(ErrorCode.MethodNotFound, `Unknown tool: "${describeUntrusted(name)}"`);
    }
    return result;
  } catch (error) {
    // EVERY branch below runs its message through redactSecrets, with no exemption:
    // this is the single choke point where error text becomes tool output, so "no
    // unredacted error text reaches tool output" stays a grep anyone can verify.
    if (error instanceof McpError) {
      // Redact in place rather than rebuilding: McpError's constructor prefixes the
      // message with "MCP error <code>: ", so re-wrapping would double the prefix.
      // `.data` is deliberately left alone: nothing here populates it. Revisit if
      // anything starts setting it.
      error.message = redactSecrets(error.message);
      throw error;
    }
    // Caller-input errors (e.g. an attachment rejection from the compose handlers, which
    // have no local catch) map to InvalidParams rather than the generic wrap below.
    if (error instanceof PathAccessError) {
      throw new McpError(ErrorCode.InvalidParams, redactSecrets(error.message));
    }
    if (error instanceof InvalidInputError) {
      throw new McpError(ErrorCode.InvalidParams, redactSecrets(error.message));
    }
    // A result, not a throw: a thrown error's message is all a client shows, and this one carries a record.
    if (error instanceof SeriesWriteError) {
      return seriesWriteErrorResult(redactSecrets(error.message), error);
    }
    const raw = error instanceof Error ? error.message : String(error);
    throw new McpError(
      ErrorCode.InternalError,
      `Tool execution failed: ${redactSecrets(raw)}`
    );
  }
});

async function runServer() {
  // Resolve the zone once, before any tool handler can fire: every email `date` renders in it
  // AND list_calendar_events reads a date-only window bound in it, so the two cannot drift.
  //
  // Runs here, not at module load: a module-level throw would make src/index.ts unimportable
  // and produce a stack trace instead of an operator-readable refusal. The refuse-vs-warn
  // rules are in resolveConfiguredTimezone (coerce.ts).
  let resolvedTimezone: { zone: string; warning?: string };
  try {
    resolvedTimezone = resolveConfiguredTimezone(getTimezone());
  } catch (err) {
    console.error(err instanceof Error ? err.message : String(err));
    process.exit(1);
  }
  if (resolvedTimezone.warning) {
    console.error(resolvedTimezone.warning);
  }
  setDefaultTimezone(resolvedTimezone.zone);
  const transport = new StdioServerTransport();
  await server.connect(transport);
  console.error('Fastmail MCP server running on stdio');
}

runServer().catch(() => {
  // Avoid logging raw error objects to prevent accidental PII leakage
  console.error('Fastmail MCP server failed to start');
  process.exit(1);
});