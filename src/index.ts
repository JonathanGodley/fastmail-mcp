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
import { FastmailAuth, FastmailConfig } from './auth.js';
import { JmapClient } from './jmap-client.js';
import { EMAIL_SORT_VALUES } from './jmap-email-filters.js';
import type { QueryResult } from './jmap-protocol.js';
import { ContactsCalendarClient } from './contacts-calendar.js';
import { CalDAVCalendarClient } from './caldav-client.js';
import { BROKEN_COLLECTION_PHRASE } from './caldav-collections.js';
import { buildEtcGmtZoneNote, buildMalformedStructureNote } from './caldav-event-display.js';
import { CALENDAR_UID_ECHO_LIMIT } from './caldav-limits.js';
import { SeriesWriteError, seriesWriteErrorResult } from './caldav-record-write.js';
import { TRANSPARENCY_VALUES } from './caldav-transparency.js';
import { CALENDAR_MAX_OCCURRENCES_PER_SERIES } from './caldav-window.js';
import { updateCalendarEventContent, deleteCalendarEventContent, describeCreateCalendarEventResult, describeUpdateCalendarEventResult } from './caldav-write-text.js';
import { coerceRecurrenceRule } from './ical-recurrence-rule.js';
import { setDefaultTimezone } from './email-formatter.js';
import { buildBrokenCollectionNote, buildAmbiguousEventNote, buildUnusableCopiesNote, calendarEventBody, excludedCountPhrase, UNCONFIRMED_COUNT_PHRASE, NOT_EXCLUDED_PHRASE, buildAttachmentListContent, simplifyIdentity, formatDraftEmailResult, formatEditDraftResult, formatSendDraftResult, formatArchiveResult, formatLabelRemoval, formatBulkEmailResult, formatSavedAttachment } from './response-formatters.js';
import { coerceStringArrayStrict, coerceBool, LENIENT_BOOL_DESC, describeUntrusted, describeUntrustedAt, etcGmtOffsetNote, clampLimit, redactSecrets, redactedJson, toolJson, registerSecret, assertKnownParams, coerceParticipants, PathAccessError, InvalidInputError, resolveUsableTimezone, resolveConfiguredTimezone } from './coerce.js';
import { composeDraftEmail } from './draft-email-handler.js';
import { sendDraftAndMaintainKeywords } from './send-draft-handler.js';
import { editDraft } from './edit-draft-handler.js';
import { assertICalTextLimits, MAX_ICAL_FIELD_BYTES, MAX_ICAL_PARTICIPANTS, MAX_ICAL_TOTAL_BYTES } from './ical-limits.js';
import { MAX_REMINDERS } from './calendar-reminders.js';
import { readThread } from './thread-handler.js';
import { runBulkReadTest } from './bulk-test-handler.js';
import { listMailboxes, createMailbox, deleteMailbox } from './mailbox-handler.js';
import { createContactTool, getContactTool, updateContactTool, deleteContactTool, listContactsTool, searchContactsTool } from './contacts-handler.js';
import { listCalendarEventsTool } from './calendar-list-handler.js';
import { completeTaskTool, createTaskListTool, createTaskTool, deleteTaskTool, listTaskListsTool, listTasksTool, updateTaskTool } from './task-tools.js';
import { listEmailsTool, searchEmailsTool } from './email-list-handler.js';
import { getEmailTool } from './email-get-handler.js';
import { MEMO_FIELD_DESC, setEmailMemo } from './memo.js';
import { SNOOZE_TOOLS, WebSessionTransport, listSnoozedEmails, snoozeEmail, unsnoozeEmail } from './snooze.js';
import { APPROVAL_PREVIEW_TOOL, approvalPreview, assertPreviewMatches, splitPreview } from './approval-preview.js';
import type { PreviewSources } from './approval-preview.js';
import createDebug from 'debug';
import { getBasicAuthHeaders } from 'tsdav';

// The calendar text bounds, rendered once in KB for the tool descriptions below so the
// documented numbers can never drift from the numbers actually enforced.
const MAX_ICAL_FIELD_KB = MAX_ICAL_FIELD_BYTES / 1024;
const MAX_ICAL_TOTAL_KB = MAX_ICAL_TOTAL_BYTES / 1024;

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

let jmapClient: JmapClient | null = null;
let contactsCalendarClient: ContactsCalendarClient | null = null;
let caldavClient: CalDAVCalendarClient | null = null;

function findEnvValue(keys: string[]): { value?: string; key?: string; wasPlaceholder: boolean } {
  const isPlaceholder = (val: string) => /\$\{[^}]+\}/.test(val.trim());
  for (const key of keys) {
    const raw = process.env[key];
    if (typeof raw === 'string' && raw.trim().length > 0) {
      if (isPlaceholder(raw)) {
        return { value: undefined, key, wasPlaceholder: true };
      }
      return { value: raw.trim(), key, wasPlaceholder: false };
    }
  }
  return { value: undefined, key: undefined, wasPlaceholder: false };
}

function getAuthConfig(): FastmailConfig {
  const tokenInfo = findEnvValue([
    'FASTMAIL_API_TOKEN',
    'USER_CONFIG_FASTMAIL_API_TOKEN',
    'USER_CONFIG_fastmail_api_token',
    'fastmail_api_token',
  ]);
  const apiToken = tokenInfo.value;
  if (!apiToken) {
    throw new McpError(
      ErrorCode.InvalidRequest,
      'FASTMAIL_API_TOKEN is required: set it in the environment or in ~/.fastmail-mcp/.env'
    );
  }
  registerSecret(apiToken);

  const baseInfo = findEnvValue([
    'FASTMAIL_BASE_URL',
    'USER_CONFIG_FASTMAIL_BASE_URL',
    'USER_CONFIG_fastmail_base_url',
    'fastmail_base_url',
  ]);

  // Opt-in for self-hosted JMAP servers (base URLs outside the Fastmail host allowlist).
  // Deliberately env-only: this kill switch is not a DXT user_config key, so it resolves
  // a single name rather than the four-name fallback.
  const unsafeInfo = findEnvValue([
    'FASTMAIL_ALLOW_UNSAFE_BASE_URL',
  ]);
  const allowUnsafeBaseUrl = unsafeInfo.value === 'true' || unsafeInfo.value === '1';

  return { apiToken, baseUrl: baseInfo.value, allowUnsafeBaseUrl };
}

function initializeClient(): JmapClient {
  if (jmapClient) {
    return jmapClient;
  }

  const auth = new FastmailAuth(getAuthConfig());
  jmapClient = new JmapClient(auth);
  return jmapClient;
}

// The snooze tools (src/snooze.ts) exist only when this is "1": they run on a web login's
// session cookie, which carries the whole account and lasts only as long as that login.
const SNOOZE_ENABLED = findEnvValue(['FASTMAIL_EXPERIMENTAL_SNOOZE']).value === '1';
let snoozeTransport: WebSessionTransport | null = null;

function initializeSnoozeTransport(): WebSessionTransport {
  if (snoozeTransport) return snoozeTransport;
  const cookie = findEnvValue(['FASTMAIL_WEB_COOKIE']).value;
  if (!cookie) {
    throw new McpError(
      ErrorCode.InvalidRequest,
      'The snooze tools need FASTMAIL_WEB_COOKIE: the __Http-s_… cookie a logged-in Fastmail web session sends to api.fastmail.com, set in the environment or in ~/.fastmail-mcp/.env'
    );
  }
  registerSecret(cookie);
  snoozeTransport = new WebSessionTransport(cookie);
  return snoozeTransport;
}

function initializeContactsCalendarClient(): ContactsCalendarClient {
  if (contactsCalendarClient) {
    return contactsCalendarClient;
  }

  const auth = new FastmailAuth(getAuthConfig());
  contactsCalendarClient = new ContactsCalendarClient(auth);
  return contactsCalendarClient;
}

function initializeCalDAVClient(): CalDAVCalendarClient | null {
  if (caldavClient) return caldavClient;

  const username = findEnvValue([
    'FASTMAIL_CALDAV_USERNAME',
    'USER_CONFIG_FASTMAIL_CALDAV_USERNAME',
    'USER_CONFIG_fastmail_caldav_username',
    'fastmail_caldav_username',
  ]).value;
  const password = findEnvValue([
    'FASTMAIL_CALDAV_PASSWORD',
    'USER_CONFIG_FASTMAIL_CALDAV_PASSWORD',
    'USER_CONFIG_fastmail_caldav_password',
    'fastmail_caldav_password',
  ]).value;

  if (!username || !password) return null;

  // The username is deliberately NOT registered: it is an email address, and hiding it would
  // mangle every message from or to that address.
  registerSecret(password);
  // The base64 credential in the form tsdav sends (Latin-1, not UTF-8). tsdav throws on a
  // character above U+00FF, and then cannot send the credential either, so there is nothing
  // more to register.
  try {
    registerSecret(getBasicAuthHeaders({ username, password }).authorization?.replace(/^Basic /, ''));
  } catch {}

  // The ORGANIZER display name is resolved here, not read from process.env inside the
  // CalDAV client, so every env-derived setting goes through the one four-name lookup
  // that lets a DXT user_config key reach the server. An unset value leaves it
  // undefined and the client falls back to the CalDAV username.
  const displayName = findEnvValue([
    'FASTMAIL_CALDAV_DISPLAY_NAME',
    'USER_CONFIG_FASTMAIL_CALDAV_DISPLAY_NAME',
    'USER_CONFIG_fastmail_caldav_display_name',
    'fastmail_caldav_display_name',
  ]).value;

  caldavClient = new CalDAVCalendarClient({ username, password, displayName });
  return caldavClient;
}

function requireCalDAVClient(): CalDAVCalendarClient {
  const client = initializeCalDAVClient();
  if (!client) {
    throw new McpError(ErrorCode.InvalidRequest, 'CalDAV not configured. Set FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD in the environment or in ~/.fastmail-mcp/.env.');
  }
  return client;
}

function getDownloadDir(): string | undefined {
  return findEnvValue([
    'FASTMAIL_DOWNLOAD_DIR',
    'USER_CONFIG_FASTMAIL_DOWNLOAD_DIR',
    'USER_CONFIG_fastmail_download_dir',
    'fastmail_download_dir',
  ]).value;
}

// The directory attachable files must live within, for outgoing-attachment sending.
// Resolved independently of the download dir (a shared value re-opens a download->
// upload round-trip; that's the operator's explicit choice, not a default). No default
// and no auto-create: an unset value leaves the capability disabled. Blank collapses to
// undefined via findEnvValue, so FASTMAIL_ATTACH_DIR="" can't resolve to cwd.
function getAttachDir(): string | undefined {
  return findEnvValue([
    'FASTMAIL_ATTACH_DIR',
    'USER_CONFIG_FASTMAIL_ATTACH_DIR',
    'USER_CONFIG_fastmail_attach_dir',
    'fastmail_attach_dir',
  ]).value;
}

// Opt-in for attaching content that is ALREADY in the account — an `attachments` item
// naming a blobId, or a part of an existing message. Separate from FASTMAIL_ATTACH_DIR
// because it crosses a different boundary: nothing is read off local disk, so the
// local-disk opt-in has nothing to say about it (see docs/security-model.md).
//
// Parsed STRICTLY: only "true" or "1" enable it. A truthy-string test would read
// FASTMAIL_ALLOW_BLOB_ATTACH="false" as ON — and "false" is exactly what the DXT checkbox
// (manifest.json `fastmail_allow_blob_attach`) sends when unchecked. Resolved through the
// four-name fallback, unlike the base-URL kill switch, so a host that only forwards
// USER_CONFIG_* spellings can still set it.
function getAllowBlobAttach(): boolean {
  const info = findEnvValue([
    'FASTMAIL_ALLOW_BLOB_ATTACH',
    'USER_CONFIG_FASTMAIL_ALLOW_BLOB_ATTACH',
    'USER_CONFIG_fastmail_allow_blob_attach',
    'fastmail_allow_blob_attach',
  ]);
  return info.value === 'true' || info.value === '1';
}

// Shared `attachments` schema + description for the compose tools. Read getAttachDir() and
// getAllowBlobAttach() at module load (same as the download `path` description reads
// getDownloadDir()), and render an honest disabled clause for whichever source is off —
// attachments have no fallback default the way downloads do, so we must not print a phantom
// root, and a caller must not be sent at a source this server would refuse.
function attachmentsDescription(forEdit: boolean): string {
  const dir = getAttachDir();
  const gate = dir
    ? `path: files must resolve within ${dir} (FASTMAIL_ATTACH_DIR); a relative path resolves against it.`
    : `path is disabled until FASTMAIL_ATTACH_DIR is set (restart to enable).`;
  const blobGate = getAllowBlobAttach()
    ? `blobId and emailId+attachmentId are enabled (FASTMAIL_ALLOW_BLOB_ATTACH=true): they read nothing off disk, and no size cap applies.`
    : `blobId and emailId+attachmentId are disabled until FASTMAIL_ALLOW_BLOB_ATTACH=true is set (restart to enable).`;
  const base =
    `Items { path | blobId | emailId+attachmentId, name?, contentType?, cid? }, each naming exactly one source: path (a local file, read and uploaded), blobId (content already in the account; name required), or emailId with attachmentId (a part of an existing message). ` +
    `${gate} ${blobGate} ` +
    `contentType defaults from the extension or the part's own type; one you give is sent as-is, right or wrong. ` +
    `Give an item a cid to embed it, referenced from htmlBody as <img src="cid:THE_CID">; an item nothing displays is still attached as an ordinary file, and the result says so. ` +
    `Local files are capped at ~25 MB each, ~45 MB in all; Fastmail's own limit governs the rest.`;
  if (!forEdit) return base;
  return base +
    ` These are added to the draft's attachments; remove some with removeAttachments, or all with clearFields:['attachments'] (not in the same call as attachments).`;
}

// How an `attachmentId` names a part, shared by download_attachment and an attachments
// item because one resolver serves both; the one difference (entry numbers) is stated here.
const ATTACHMENT_REF_DESC =
  'One of four forms, tried in this order against every part: (1) a partId from get_email_attachments; (2) a blobId; (3) cid:<value> for an embedded image, with the cid from get_email (only the first "cid:" is stripped); (4) an entry number counting from 0 in the get_email_attachments listing. So digits match a partId first, since partIds are digit strings. ' +
  'A cid: value matching several parts, or a number with anything else in it, is refused. Entry numbers shift with the listing: download_attachment accepts one, but attaching to outgoing mail refuses a reference that resolved only as an entry number. Prefer a partId or blobId wherever you reuse it.';

// The item schema is FLAT, with the exactly-one-source rule stated in prose: item-level
// `oneOf` branches would hide the key list for no enforcement gain, since the SDK does not
// validate inputSchema and coerceAttachments is the only real gate. (A TOP-LEVEL oneOf would
// leave `properties` undefined and make assertKnownParams reject every call.) No `required`:
// no single key is required on every item.
function attachmentsSchemaProperty(forEdit: boolean, leadIn = '') {
  return {
    type: ['array', 'string'],
    items: {
      type: 'object',
      properties: {
        path: { type: 'string', description: 'Source file to read off this machine and upload: within FASTMAIL_ATTACH_DIR, absolute or relative to it. (download_attachment\'s `path` is the opposite: a destination.) One of the three sources.' },
        blobId: { type: 'string', description: 'A blob already in this account, referenced rather than uploaded (needs FASTMAIL_ALLOW_BLOB_ATTACH). It has no filename, so `name` is required; contentType is inferred from it. One of the three sources.' },
        emailId: { type: 'string', description: 'Message whose part to attach, together with attachmentId (needs FASTMAIL_ALLOW_BLOB_ATTACH): the way to forward some of another message\'s attachments. Name and type default to the part\'s own. One of the three sources.' },
        attachmentId: { type: 'string', description: 'The part of emailId to attach. ' + ATTACHMENT_REF_DESC },
        name: { type: 'string', description: "Filename recipients see: defaults to the file's basename or the part's name; required with blobId." },
        contentType: { type: 'string', description: 'MIME type, e.g. application/pdf. Defaults from the file extension, from `name` (blobId), or from the part itself.' },
        cid: { type: 'string', description: 'Content-ID to embed this item under, referenced from htmlBody as <img src="cid:THE_CID">: up to 64 letters, digits, dots, dashes or underscores, distinct per item ("cid:logo" and "<logo>" are normalised). ii-<hex>@inline.invalid is reserved for this server.' },
      },
    },
    description: leadIn + attachmentsDescription(forEdit) + LENIENT_OBJECT_LIST_DESC,
  };
}

// Shared `participants` schema for the two calendar write tools.
//
// The shared text has to say that a named attendee CAN be mailed: the server's scheduling
// layer emits invitations, updates and cancellations with no send_draft call, so a caller
// reasoning "only send_draft transmits" gets this one wrong. `notify` decides whether it does.
//
// The type is widened to ['array', 'string'] so a validating client does not reject the
// JSON-string form coerceParticipants accepts before dispatch.
function participantsSchemaProperty(leadIn: string, omitted: string) {
  return {
    type: ['array', 'string'],
    items: {
      type: ['object', 'string'],
      properties: {
        email: { type: 'string', description: `Participant email address (max ${MAX_ICAL_FIELD_KB}KB)` },
        name: { type: 'string', description: `Participant display name (optional, max ${MAX_ICAL_FIELD_KB}KB)` },
      },
      required: ['email'],
    },
    description:
      leadIn +
      ` Can send mail: the server can email attendees from this account (an invitation, an update, a cancellation), with no send_draft call, as \`notify\` decides.${omitted ? ` ${omitted}` : ''}` +
      ` Each entry is { email, name? } or a bare email-address string; any other shape is refused naming its position (participants[2]).` +
      ` The whole array may also be sent as a JSON string ('[{"email":"a@example.com"}]'); a comma-joined list is refused.`,
  };
}

// The repeat rule as create and update take it (#146); `coerceRecurrenceRule` in ical-recurrence-rule.ts.
function recurrenceRuleSchemaProperty(use: string, rules: string) {
  return {
    type: ['object', 'string'],
    description:
      `${use}, in the shape get_calendar_event shows: { frequency, interval?, byDay?, count? or until? }, as an object or as one JSON string. With neither count nor until it repeats forever. Any other part is refused. ` +
      'Each occurrence keeps the clock time of `start` in the zone the event is written in. What is kept is how long `start` to `end` lasts, so where the first occurrence runs across a daylight-saving change the others can end at another clock time; the response then says the length. A start of a repeating event in an hour daylight saving skips is kept as given: that occurrence falls later that day (02:30 at 03:30), the others at the time given, and the response gives when it really falls. It is refused where it is read in one zone and stored in another. An end in a skipped hour, or a start in the second pass of a repeated one, is refused with a rule; an end in that second pass is taken with its offset. A month or year without the start\'s date (the 31st, 29 February) has no occurrence. ' +
      rules,
    properties: {
      frequency: { type: 'string', description: '"daily", "weekly", "monthly" or "yearly". Weekly alone repeats on the weekday of `start`, monthly alone on its day of the month.' },
      interval: { type: ['integer', 'string'], description: 'Every how many days, weeks, months or years; default 1. On a weekly rule a week runs Monday to Sunday.' },
      byDay: {
        type: ['array', 'string'],
        items: { type: 'string' },
        description: 'Weekly: every weekday it repeats on, by name (["saturday", "sunday"]). Monthly: one weekday of the month, "1st" to "5th" or "last" (["2nd tuesday"]); a month with no 5th has no occurrence. It must include the day `start` falls on in the event\'s zone. Not for daily or yearly.' + LENIENT_LIST_DESC,
      },
      count: { type: ['integer', 'string'], description: 'How many occurrences, the first included. Not with until.' },
      until: {
        type: 'string',
        description: `When the series ends. A date includes that whole day in the event's zone, and is the only form an all-day event takes; a time with no Z or offset is on the ${CONFIGURED_TIMEZONE} clock, as reads show it, whatever \`timeZone\` says, except on a floating event, which has a clock of its own and takes no other time; it takes the spellings \`start\` takes; an occurrence starting at that time is included.`,
      },
    },
  };
}

// Shared by the task tools (#197).

const TASK_BROKEN_DESC =
  'A trailing "Note:" line names any collection the server failed to list, which was not looked in and may be a task list. ';

const TASK_ID_DESC =
  'The task\'s `id` or `url` from a list_tasks row. An id that several tasks have is refused, naming each one\'s url, or, where an error cannot show one whole, the call that returns it. Where the server answers a url with records at several spellings of the address, the url means the one spelled as passed, and the call is refused where none is.';

const TASK_LIST_ID_DESC =
  'The task list\'s `url` or `name` from list_task_lists. A name is matched case-sensitively, and one that several lists have is refused, naming their urls, or, where an error cannot show one whole, the call that returns it.';

/** `due` on both tools that take one; `zone` is where a time with no zone of its own is read. */
const taskDueDesc = (zone: string) =>
  `When the task is due: a date alone, or a time. Only these spellings: 2026-04-07, 2026-04-07T14:00:00, 2026-04-07T14:00:00Z or 2026-04-07T14:00:00+10:00 (or +1000). A time with no Z or offset is a clock in \`timeZone\`, else in ${zone}, and is stored as given, even one daylight saving skips (the result then has \`skipped\`, saying when it really falls). One with Z or an offset is that instant, stored on the clock of ${zone}, and is refused in the second pass of an hour that comes twice when daylight saving finishes.`;

const TASK_ZONE_DESC =
  'IANA zone name (e.g. "Australia/Sydney") that `due` is read and stored in. Only with a `due` that has a time and no Z or offset; refused alone, as null, blank or "floating", and as an abbreviation such as "EST".';

/** `recurrenceRule` on both tools that take one; `use` is each tool's own. */
function taskRuleSchemaProperty(use: string) {
  return {
    type: ['object', 'string'],
    description:
      `${use} { frequency, interval?, byDay?, count? or until? }, as an object or as one JSON string. With neither count nor until it repeats forever. Any other part is refused. ` +
      'The task keeps the clock time of `due` in its own zone on every date. A month or year without the date of `due` (the 31st, 29 February) is passed over.',
    properties: {
      frequency: { type: 'string', description: '"daily", "weekly", "monthly" or "yearly". Weekly alone repeats on the weekday of `due`, monthly alone on its day of the month.' },
      interval: { type: ['integer', 'string'], description: 'Every how many days, weeks, months or years; default 1. On a weekly rule a week runs Monday to Sunday.' },
      byDay: {
        type: ['array', 'string'],
        items: { type: 'string' },
        description: 'Weekly: every weekday it repeats on, by name (["saturday", "sunday"]). Monthly: one weekday of the month, "1st" to "5th" or "last" (["2nd tuesday"]); a month with no 5th is passed over. It must include the day `due` falls on. Not for daily or yearly.' + LENIENT_LIST_DESC,
      },
      count: { type: ['integer', 'string'], description: 'How many times it falls due, the first included. Not with until.' },
      until: {
        type: 'string',
        description: 'The last date or time it can fall due. A date includes that whole day, and is the only form a task whose `due` is a date alone takes; a time with no Z or offset is on the task\'s own zone\'s clock. Spelled as `due` is.',
      },
    },
  };
}

/** The `reminders` parameter of the two calendar write tools (#200); `rules` is each tool's own. */
function remindersSchemaProperty(rules: string) {
  return {
    type: ['array', 'string'],
    items: {
      type: 'object',
      properties: {
        amount: { type: ['integer', 'string'], description: 'Timed event: how many of `unit`; 0 is at the start itself.' },
        unit: { type: 'string', enum: ['minutes', 'hours', 'days', 'weeks'], description: 'Timed event: the unit of `amount`.' },
        when: { type: 'string', enum: ['before', 'after'], description: 'Timed event: "before" (default) or "after" the start.' },
        daysBefore: { type: ['integer', 'string'], description: 'All-day event: days before the day it starts; 0 is that day.' },
        at: { type: 'string', description: 'All-day event: 24-hour clock time on that day, such as "09:00".' },
        action: { type: 'string', enum: ['display', 'email'], description: '"display" (default) or "email".' },
        relativeTo: { type: 'string', enum: ['start', 'end'], description: 'Timed event: "end" counts `amount` before or after the end.' },
        unsupported: { type: 'boolean', description: 'Only on an entry get_calendar_event showed with it: pass that entry back unchanged.' },
        trigger: { type: 'string', description: 'Only beside `unsupported`, as shown. It cannot set a reminder.' },
      },
    },
    description:
      `Reminders (at most ${MAX_REMINDERS}). On a timed event each is { amount, unit, when? }: { amount: 30, unit: "minutes" } is 30 minutes before the start, ` +
      '{ amount: 1, unit: "days" } or 24 hours the same clock time the day before, { amount: 10, unit: "minutes", when: "after" } 10 minutes after it, and adding `relativeTo: "end"` to that one makes it 10 minutes after the end. ' +
      'On an all-day event each is { daysBefore, at }, both required: { daysBefore: 1, at: "09:00" } is 9am the day before, { daysBefore: 0, at: "08:00" } 8am on the day. The form for the other kind of event is refused. ' +
      '`action` is "display" (a notification, the default) or "email": the server emails this account at that time, with no send_draft call. ' +
      `${rules} The whole array may also be sent as a JSON string.`,
  };
}

/**
 * How `calendarId` is matched, said ONCE for the two tools that take one: the read and the
 * write path resolve it through ONE function, so everything below holds on both (#173).
 * `update_calendar_event` takes no calendarId, so these two are the whole set.
 */
const CALENDAR_ID_MATCHING_DESC =
  'The calendar\'s `id`/URL from list_calendars, or its display name, matched case-sensitively with surrounding ' +
  'whitespace ignored. A value matching no calendar, or a name matching more than one, is refused naming the ' +
  'candidates, or, where an error cannot show one whole, the call that returns it; the URL form is never ambiguous.';

/**
 * What `eventId` accepts, on all four tools that take one, written once because all four
 * resolve the id through one lookup (#137).
 */
const CALENDAR_EVENT_ID_DESC =
  ' Takes the event\'s `id` or the `url` from a list_calendar_events row, which addresses one record.';

/**
 * How the three write tools refuse an id (#101, #239, #347). get_calendar_event answers these cases
 * instead, and says so in its own description.
 */
const CALENDAR_WRITE_ID_DESC =
  ' An id two calendars share, a url that is also another record\'s id, or an id matched to a record that did not ' +
  'come back whole, or that came back at an address not asked for or not inside the calendar read, is refused with ' +
  'nothing changed, naming each record and, where one exists, the id or url that reaches one alone, or, where an error cannot show that whole, the call that returns it.';

function getTimezone(): string | undefined {
  return findEnvValue([
    'FASTMAIL_TIMEZONE',
    'USER_CONFIG_FASTMAIL_TIMEZONE',
    'USER_CONFIG_fastmail_timezone',
    'fastmail_timezone',
  ]).value;
}

// The zone in force for calendar reads, so the descriptions can say "no timeZone means THIS
// zone". Reads the environment directly, not `setDefaultTimezone`'s stored value: TOOLS is
// built at module load, before runServer calls `setDefaultTimezone`. Resolved as runServer
// resolves it; where that throws, runServer exits before any client reads a description, and
// the fallback only keeps this module importable.
const CONFIGURED_TIMEZONE = (() => {
  let zone: string;
  try {
    zone = resolveConfiguredTimezone(getTimezone()).zone;
  } catch {
    zone = resolveUsableTimezone(getTimezone());
  }
  return `${zone}${etcGmtOffsetNote(zone)}`;
})();

// search_emails' after/before (#269); list_calendar_events and snooze_email word their own.
const RELATIVE_DATE_PARAM_DESC =
  'A relative date is the local date it names, read like a date: today, yesterday, tomorrow, or a whole number ' +
  'up to 9999 then d, w, m or y (7d, 2w, 3m, 1y) counted back from today in that zone; + counts ahead (+7d) and - ' +
  'is the same as none. Months and years step the calendar, clamped to the month\'s last day. A trailing "Note:" ' +
  'line gives the instant each relative bound resolved to.';

// How both calendar reads show a series' repeat (#257, #167); `parseRecurrenceRule` in ical-recurrence-rule.ts.
const CALENDAR_RECURRENCE_RULE =
  '`recurrenceRule` is the repeat rule as an object of the parts it states, named in full (`byDay` such as "1st monday" or "last friday"; `byMonth` is numbered under a non-gregorian `rscale`), with `until` shown like `start` and `interval` 1 and `firstDayOfWeek` monday left out; a rule this server cannot read whole is in `unparsedRecurrenceRule` as stored. ' +
  '`recurrenceDates` joins the extra occurrence dates, each on its own line\'s clock (the configured one, a floating clock or an unresolved zone\'s) with nothing saying which: proof that other dates exist, not a timetable. ' +
  'A series that only lists its dates (`recurrenceDates`, no rule) is matched by a list_calendar_events window over its own start alone, so a window that misses that start returns nothing for it, unmarked.';

// How both calendar reads show a time (#257); `presentCalendarEvent` in caldav-event-display.ts.
const CALENDAR_READ_TIMES =
  `Times are on the ${CONFIGURED_TIMEZONE} clock: \`start\`/\`end\` is a plain local time, or a date when all-day, whatever zone the event is stored in. Only a time in the second pass of an hour repeated when daylight saving ends carries an offset; a year outside 0001-9999 is UTC with Z; a series master stored in UTC keeps its UTC times with Z. An event stored in that zone, in UTC or as all-day carries nothing more. A side stored in another named zone adds \`native\` ({ timeZone, start, end, endTimeZone }: that side on its own clock). \`floating: true\` means \`start\` has no zone and is shown as written, as is \`end\` unless zoned; \`endFloating: true\` means only \`end\` is. \`recurrenceId\` follows the same rule and is what \`occurrence\` takes.`;

const TASK_TIMES_DESC =
  `Every time shown is on the task's own \`timeZone\` clock, as stored and with no offset, unlike the calendar tools, which show the configured zone's (${CONFIGURED_TIMEZONE}); a \`due\` that is a date alone has no zone, and \`completedAt\` is in UTC. `;

// How a call names one occurrence (#146); `resolveOccurrence` in caldav-occurrence-resolve.ts.
const CALENDAR_OCCURRENCE_DESC =
  `pass that occurrence's \`recurrenceId\` from list_calendar_events, or for the first occurrence, whose row has none, the row's \`start\`. Spellings: a date (YYYY-MM-DD) for an all-day series and only for one, a Z or offset instant, or a time with no Z/offset read on the ${CONFIGURED_TIMEZONE} clock, as list_calendar_events shows it; for a floating series, its own clock as the row shows it, never Z or an offset. One that is not an occurrence of the series, a deleted one included, is refused. null reads as omitted.`;

// What a write to a repeating event does with values it already has (#146).
const CALENDAR_NO_CHANGE_DESC = ' Where it already has every value passed, nothing is written and the response says so.';

// How a write says which part of a repeating event it is for (#146); `writeScope` in caldav-write-scope.ts.
const CALENDAR_SCOPE_DESC =
  'On a repeating event a call names exactly one part: `occurrence` for one occurrence, `fromOccurrence` for one and every later one, or `series: true` for all. None or more than one is refused, and so is any on an event that does not repeat.';

// Wrap a boolean parameter's description with LENIENT_BOOL_DESC. Adds sentence-ending
// punctuation first when the description lacks it, so the two clauses don't run
// together — the descriptions here are not uniformly punctuated.
function lenientBool(description: string): string {
  // Look past a trailing bracket before deciding: "...by default.)" is already stopped,
  // while "...(default: true)" is not.
  const needsStop = !/[.!?]$/.test(description.trimEnd().replace(/[)\]]+$/, ''));
  return description + (needsStop ? '.' : '') + LENIENT_BOOL_DESC;
}

// Shared scope-control descriptions for the read tools. The base constants say only what
// holds for any tool with a single `mailbox` scope (list_emails and search_emails); the
// SEARCH_-prefixed ones add the clauses for the multi-mailbox arrays, which only
// search_emails has. Do not fold a search-only clause back into a base constant, or it
// starts describing parameters list_emails doesn't have.
const EXCLUDE_DRAFTS_DESC =
  lenientBool('Drafts are included by default; true omits them from the results and the total.');
// What "excluded" means: JMAP's only exclusion operator, inMailboxOtherThan, is SOLELY-IN.
// Said plainly because the flag names ("include Trash") imply the opposite reading, under
// which a caller would conclude a cross-filed message must be missing and re-run. Stated
// once in each tool description, not on the flags.
const SOLELY_IN_CAVEAT =
  'Exclusion is "solely in": a message is withheld only when every mailbox it is filed in is excluded, so one in both Trash and a folder that is not excluded is returned and is not in the withheld count.';
const INCLUDE_TRASH_DESC =
  lenientBool('Trash is excluded by default; true includes it.');
const INCLUDE_SPAM_DESC =
  lenientBool('Spam (the junk folder) is excluded by default; true includes it.');

const ASCENDING_DESC =
  lenientBool('Reverse the default order (newest, largest or Z to A first). Messages with an equal key stay newest first either way.');

// Shared by list_emails and search_emails. Both tool descriptions must carry
// KEYWORD_MARK_CAVEAT, because the isAnswered/isForwarded descriptions point to it.
const IS_UNREAD_DESC = lenientBool('true = only unread; false = only read');
const IS_PINNED_DESC = lenientBool('true = only pinned/flagged; false = only un-pinned; a row\'s isFlagged is this same mark, the one pin_email sets');
const IS_ANSWERED_DESC =
  lenientBool('true = only messages marked replied-to ($answered); false = only those without. false is not "awaiting my reply": it also matches your sent mail, drafts and newsletters, so pair it with mailbox:"inbox". The mark is per stored copy (see the tool description).');
const IS_FORWARDED_DESC =
  lenientBool('true = only messages marked forwarded ($forwarded); false = only those without. The mark is per stored copy (see the tool description).');
const KEYWORD_MARK_CAVEAT =
  'isAnswered/isForwarded test a mark kept per stored copy: replying marks only the copy replied to, so other copies (a duplicate delivery, a copy in another folder) and earlier messages in the thread still match isAnswered:false, and a reply sent by a client that never sets the mark is not recorded.';

const SORT_BY_DESC =
  'Order by (default "date", the received time). "sentAt" is the send time the sender claims, "size" the whole message in bytes, "from"/"to" the first address\'s display name (else the address), ignoring case, and "subject" the server\'s subject order, which ignores leading Re:/Fwd:. A missing From, To or Subject sorts as empty. Direction comes from ascending.';

// The reliability contract that makes silence trustworthy. The no-note guarantee leads as
// its own sentence (a skimming model must hit "no note => trustworthy" first).
//
// Each note is quoted through the phrase constants buildExclusionNote itself emits, never
// hand-copied: telling a caller to look for a string the server never prints reads to it
// as "no note", which is the one conclusion this contract exists to make safe. Only the
// lead sentence differs between the tools, because on search_emails the caller can have
// withheld messages itself.
const SCOPE_NOTE_ACTIONS =
  `A note saying "${excludedCountPhrase('Trash/Spam')}" means re-run with includeTrash:true / includeSpam:true, or mailbox:"trash"/"junk", to see those matches; ` +
  `one saying "${UNCONFIRMED_COUNT_PHRASE}" or "${NOT_EXCLUDED_PHRASE}" means re-run to be sure. ` +
  'With mailbox set, only that folder is searched and no note appears.';

const SCOPE_RELIABILITY_CONTRACT =
  'With no mailbox set, no note means nothing was withheld: no message filed only in Trash/Spam matched, so do not re-run with includeTrash/includeSpam to check. ' +
  SCOPE_NOTE_ACTIONS;

// search_emails' scope arrays land on opposite sides of the disable rule, which a caller
// would guess wrong from symmetry. The lead sentence is qualified because excluding
// Trash/Spam through excludeMailboxes makes the unqualified promise literally false.
const SEARCH_SCOPE_RELIABILITY_CONTRACT =
  'With no mailbox or requiredMailboxes set, no note means nothing was withheld beyond what you excluded yourself: no message filed only in Trash/Spam matched, apart from any Trash/Spam you named in excludeMailboxes, so do not re-run with includeTrash/includeSpam to check. ' +
  SCOPE_NOTE_ACTIONS +
  ' requiredMailboxes, like mailbox, turns the default exclusion and its note off; excludeMailboxes does not, though any Trash/Spam role you name there leaves the default set.';

// The forms every mailbox-taking parameter accepts, scalar and array alike. They resolve
// through a single matcher, so they are written once. The role sentence is the one silent
// case: every other misreading is refused by an error that names the fix.
const MAILBOX_REF_FORMS =
  'An id, a role (inbox, archive, sent, drafts, trash, junk), a folder name, or a "/"-separated path such as Archive/2026/Receipts, as list_mailboxes shows it; names and paths ignore case. ' +
  'A role wins over a folder of the same name, which is then reached by its id, or by its path if nested. ' +
  'An unknown or ambiguous value is refused, saying what to use.';

// Anything specific to the multi-mailbox arrays belongs in SEARCH_MAILBOX_PARAM_DESC.
const MAILBOX_PARAM_DESC =
  'Mailbox to scope to. ' + MAILBOX_REF_FORMS +
  ' Setting it searches exactly that mailbox, Trash or Spam included, with no default exclusion. A blank value is refused; omit it for every mailbox.';

// search_emails' `mailbox`, which is the one-element case of requiredMailboxes.
const SEARCH_MAILBOX_PARAM_DESC =
  MAILBOX_PARAM_DESC +
  ' mailbox:"X" is the same query as requiredMailboxes:["X"]; given both, a message must be in all of them.';

// The two multi-mailbox scope arrays (#26).
const SCOPE_ARRAY_REJECT_DESC =
  ' An entry that fails to resolve refuses the whole call, naming every failing entry; a non-string entry is refused by index.';

const REQUIRED_MAILBOXES_PARAM_DESC =
  'Mailboxes the message must be filed in, all of them (e.g. mail carrying several labels at once). ' +
  'Each entry is a mailbox reference, in the forms `mailbox` takes.' + SCOPE_ARRAY_REJECT_DESC +
  ' Like mailbox, this is an explicit scope: the default Trash/Spam exclusion and its note are off.';

const EXCLUDE_MAILBOXES_PARAM_DESC =
  'Mailboxes to exclude, solely in (JMAP inMailboxOtherThan): a message is hidden only when every mailbox it is filed in is excluded, so one in the Inbox plus an excluded label is still returned. ' +
  'Nothing offers strict exclusion; for that, filter the results yourself. ' +
  'Each entry is a mailbox reference, in the forms `mailbox` takes.' + SCOPE_ARRAY_REJECT_DESC +
  ' The entries join the default Trash/Spam exclusion as one set, so a message in Trash and an excluded label is hidden though neither exclusion alone would hide it. ' +
  'The default exclusion and its note stay on, except that naming Trash or Spam here takes that role out of the default set, and the note stops suggesting includeTrash/includeSpam. ' +
  'With requiredMailboxes, a message must be in every required mailbox and in at least one outside the excluded set.';

// The mailbox a draft is filed into, shared by nothing else: draft_email's mode:'new' is
// the only place that picks a save destination without moving anything.
const DRAFT_MAILBOX_PARAM_DESC =
  'Mailbox to save the draft into; defaults to the mailbox with the drafts role. It sets no From ' +
  'or recipients. A draft saved anywhere but Drafts cannot be sent until it is moved back there ' +
  'with move_email, so use this to park a draft, not for one you are about to send. ' + MAILBOX_REF_FORMS;

const STATS_MAILBOX_PARAM_DESC =
  'Mailbox to report on; omit it for every mailbox. ' + MAILBOX_REF_FORMS;

const LIST_PARENT_PARAM_DESC =
  'List only the direct children of this mailbox, not grandchildren; omit it for every mailbox. Not with topLevelOnly. ' + MAILBOX_REF_FORMS;

const CREATE_PARENT_PARAM_DESC =
  'Mailbox to nest the new one under; omit it for the top level. ' + MAILBOX_REF_FORMS;

const DELETE_MAILBOX_PARAM_DESC =
  'The mailbox to delete. ' + MAILBOX_REF_FORMS;

// The string forms a lenient list parameter accepts, appended to its description: the
// widened type says a string is accepted but not WHICH strings (#98). The OBJECT-item lists
// (attachments, the contact entry lists) read a whole-value string ONLY as a JSON array, so
// they take LENIENT_OBJECT_LIST_DESC instead; promising them a comma-separated list would
// advertise a shape that errors.
//
// Declared HERE, above the first description that appends it: those are `const`
// initialisers evaluated in file order, and a reference from further up would hit the
// temporal dead zone.
//
// `participants` says it in its own words, deliberately: its sentence carries a worked JSON
// example of the object shape. Do not replace it with a constant for uniformity.
//
// Guarded by the `array-side schema drift guard` in src/built-server.test.ts, which states
// its own bounds.
const LENIENT_LIST_DESC =
  ' Accepts an array, or a single value, comma-separated string or JSON-encoded array as one string.';

const MAILBOX_LIST_COMMA_DESC =
  ' A string splits on every comma, so a name or path containing one must go in an array.';

// The recipient lists (to/cc/bcc/replyTo on draft_email and edit_draft) FAIL CLOSED through
// coerceStringArrayStrict. Said on the surface because a dropped recipient field turns into
// an outcome the caller would not question: a reply that quietly reverts to reply-all, an
// edit that reports success while changing nothing. All four fields go through the same
// coercion, so this is appended to each tool's `to` only, and cc, bcc and replyTo point there.
//
// WHAT AN EMPTY WHOLE VALUE MEANS IS NOT SAID HERE, and must not be: the answer differs
// between the two tools (draft_email reads it as absence, edit_draft refuses it), so each
// tool says it once. So does the entry syntax, on each tool's `to`.
const RECIPIENT_LIST_STRICT_DESC =
  ' A value that cannot be read as a list of addresses rejects the whole call naming this parameter; it is never ignored. A non-string or blank entry is rejected by index.';

const RECIPIENT_SPLIT_DESC =
  ' A string or an array entry naming several is split at each ";" or comma between them, and after an address that starts a recipient (ann@example.com via List <list@example.com> is two), so put a display name holding a comma, a ";" or an address in double quotes: "Smith, John" <john@example.com>.';

// The denial is spelled out: a caller who has just read the comma-separated form on a sibling
// parameter is exactly the one who will try it here.
const LENIENT_OBJECT_LIST_DESC =
  ' Accepts an array, or a JSON-encoded array as one string; a comma-joined string is not accepted.';

const labelMailboxesDesc = (verb: 'add' | 'remove') =>
  `Mailboxes to ${verb} as labels. Each entry: ` + MAILBOX_REF_FORMS + ' One failing entry refuses the whole call.' +
  LENIENT_LIST_DESC + MAILBOX_LIST_COMMA_DESC;

// Shared by every tool that changes a message's filing, delete included.
const SEEN_AGGREGATE_DESC =
  'The read state can flip to read: a message shows as read only when every mailbox copy of it is, so dropping an unread copy (typically the Inbox one) can make it read.';

// Shared by all four label tools (#133): the namespace, which a caller cannot infer from
// "label" alone.
const LABEL_NAMESPACE_DESC =
  ' Labels are the Inbox and your own labels; naming a folder (any other role mailbox) is refused. The Inbox counts as a label: removing it archives the message, and adding it puts the message back in the Inbox.';

// Shared by remove_labels and bulk_remove_labels: where a message lands when its last
// mailbox is removed, which a caller cannot otherwise predict.
// The Scheduled re-assert caveat is the same hazard as #130 (filed for archive_email);
// unmeasured on this path.
const LABEL_REMOVAL_RESCUE_DESC =
  ' Removing the last mailbox a message is in files it in Archive (found by role) instead. A label the message does not carry changes nothing for it.' +
  ' It acts on exactly the messages named, not their conversations. ' + SEEN_AGGREGATE_DESC +
  ' A message also in Scheduled may come back as a failure.';

// The simplified location + status fields, shared by every read tool. The rare
// unresolvedMailboxIds field is intentionally NOT here (docs/reference/responses.md only, not this per-call
// surface). (#49)
const LOCATION_FIELDS_DESC =
  '`roles` says where a message is filed, as JMAP roles: inbox, archive, sent, drafts, trash, junk (the folder shown as "Spam"; there is no "spam" role). `mailboxes` holds folder names, which the user can rename, so never identify a folder by one. The two are the same set (a message can be in several) but not aligned by position, since a custom folder has no role: test membership, e.g. roles.includes("trash"). The is* flags are status, not location: a draft in Trash reads isDraft:true with roles:["trash"]. isAnswered/isForwarded appear only when true.';

// Shared by the compact-listing read tools. Names the trap behind #59: concluding from a
// `preview` and a large `size` that the body's content was absent, without get_email.
const PREVIEW_SIZE_DESC =
  '`preview` is a snippet of about 256 characters, not the body. `bodyTextSize` is the whole text body in bytes, quoted history included; a message with no plain-text part carries `bodyHtmlSize` instead. When either is much larger than the preview, read get_email before concluding something is absent. `size` is the whole message with attachments and images, not a body length.';

// The hand-rolled threading hazard, stated on draft_email's inReplyTo; references points to
// it. The splinter behaviour was observed (#68).
const THREAD_SPLINTER_DESC =
  'Threading hazard: Fastmail also threads by subject. A draft carrying these headers under a subject that does not match the thread\'s gets a new thread, later drafts replying to the same message join that one even with the right subject, and deleting the drafts does not undo it. It shows only in the Fastmail UI (recipients thread normally, and sending resolves it). To reply on a thread, prefer mode:\'reply\'.';

// The `fields` projection: one sentence in the tool description (why you would reach for
// it), the full contract in the parameter description. (#69, #79)
const FIELDS_TOOL_DESC =
  '`fields` returns only the fields you name, for when the default shape is too large for one response.';

const SENT_AT_DESC =
  'sentAt is the send time the sender claims (its Date header), rendered like date and unverified, so it can be wrong or forged; date is when Fastmail received the message.';

const LIST_SENT_AT_DESC =
  SENT_AT_DESC + ' Here sentAt appears only when named in fields, e.g. fields:["id","date","sentAt"].';

// The part of the `fields` contract every read tool shares; what a tool fills, or keeps
// alongside a projected body, is said by the tool's own suffix.
const FIELDS_PARAM_DESC =
  'Return only these simplified fields, e.g. ["id","subject","from","date","threadId"], to keep a many-message read inside one response. Names must match the simplified field names exactly (camelCase); an unknown name is refused with the valid list. An empty array is refused; omit it for the default shape. Not with raw:true. A field a message lacks is absent, so a projection can come back as {}. Naming mailboxes or roles also brings unresolvedMailboxIds when an id could not be resolved.';

// Shared by get_email and get_thread: without these a stripped body would read as verbatim.
const FIELDS_BODY_SIGNALS_DESC =
  ' A projected bodyText keeps its signals (bodyTextFromHtml, quotedBytesStripped, quotedStripSkipped, bodyTextUnavailable) unasked, and bodyHtmlSize beside bodyTextFromHtml or bodyTextUnavailable.';

const FIELDS_LIST_DESC =
  ' bodyText, bodyTextFromHtml, bodyHtml, attachments, forwardedMessageId and sourceEmailId are accepted but never filled here: use hasAttachment, isForwarded and bodyTextSize (a projected bodyTextSize brings bodyHtmlSize along on a message with no plain-text part), or read get_email.';

function fieldsSchemaProperty(suffix: string) {
  return {
    type: ['array', 'string'],
    items: { type: 'string' },
    description: FIELDS_PARAM_DESC + suffix + LENIENT_LIST_DESC,
  };
}

// Paging: one sentence in each tool description, the full contract in the parameter
// description. (#51)
const POSITION_TOOL_DESC =
  'Results are one page: the summary line gives the total number of matches and, while more remain, a `nextPosition` to pass back as `position`. No `nextPosition` means you have seen every match.';

const POSITION_PARAM_DESC =
  'Results to skip: a 0-based offset into the full match set, and the way past `limit` (limit:50, then position:50, position:100). Pass the previous response\'s `nextPosition` rather than computing it, and keep the same filters, sortBy and ascending on every page. The Trash/Spam withheld-count note covers the whole match set and repeats on every page, so never add notes up across pages. A position past the end returns an empty page with the real total. A whole number, 0 or more.';

// The contacts version of POSITION_PARAM_DESC, with the order a page follows (measured: #94).
const CONTACT_POSITION_PARAM_DESC =
  'Contacts to skip (0-based); omit it for the first page. Pass the previous response\'s `nextPosition`. Pages follow first name, then surname, then uid, compared byte by byte (capitals before lowercase, accented letters last), cards with no first name first. Past the end you get an empty page and the real total.';

function positionSchemaProperty() {
  return {
    type: ['number', 'string'],
    description: POSITION_PARAM_DESC,
  };
}

// Shared by every tool that emits an attachment listing (#13).
const UNION_SCOPE_DESC =
  'Attachment entries include images embedded in the message body, not only "attached" files.';

// The two keys a simplified attachment entry gains for embedded images. Deliberately NOT
// on get_email_attachments: it returns raw JMAP parts, which have no derived flag. (#13)
const INLINE_PAIR_DESC =
  'Entries for embedded images carry two more keys. isInline:true means the server routed the part into the body or the sender marked it inline, so it also covers an ordinary file labelled inline. `cid` is its Content-ID, what a cid: reference in the HTML points at and what download_attachment takes as cid:<value>. Both are omitted when they do not apply (isInline is never false), and both are sender-declared like `name` and `contentType`: never a reason to treat a part as harmless.';

// Shared by every tool that shows a caller a Content-ID this server manages (get_email,
// get_email_attachments). The value looks stable within one response, which is why it
// needs saying. (#13)
const MINTED_CID_NONDURABILITY =
  'An identifier this server minted for a quoted image belongs to one stored message: a new reply or forward of the same original mints others, so pass one back only from the message you just read, and never author one.';

// The bound on what a quoted or forwarded body pulls along with it, stated on draft_email
// because it is a bytes-out disclosure. Reply and forward differ only in the escape hatch
// they offer — omit {{quote}}, or ride as .eml — never in the bound itself (#13).
const CARRIED_IMAGE_BOUND_DESC =
  'A part is carried when the original\'s body references it and its sender declared it an image (image/*); that type is not verified, and there is no size or count limit.';

const SIGNATURE_IS_SIGN_OFF_DESC =
  '{{signature}} is the sign-off: it expands to the identity\'s signature, closing line included ("Kind regards," and the name), so write no closing line of your own above it unless list_identities shows a signature without one.';

const JOIN_RESULT_DESC =
  'The result shows each join: the lines around every inserted block, and the spacing there (blank lines in text, the markup either side in html). Check it for a closing line of yours above the signature, spacing unlike the canonical shape, the signature below the history, and prose below {{forward}}. Join lines are display text, never input for bodyEdits.find; to repair a join, pass the result\'s bodyHash to edit_draft with bodyEdits.';

// The five bulk tools whose ids go straight to one Email/set. bulk_remove_labels also writes one,
// but reads each message's filing first and can refuse the batch before writing; its own sentence says so.
const BULK_PARTIAL_FAILURE_DESC =
  'If the server rejects some ids, the call fails saying how many succeeded and why the rest failed, and the ones updated stay updated; if it rejects the whole write, it fails with the server\'s error and nothing changes.';

// Shared by the reads that fetch no attachment parts (list_emails, search_emails, default
// get_thread). Without it, hasAttachment:false reads as "no images". (#13)
const COMPACT_ATTACHMENT_DESC =
  'These results carry hasAttachment but no attachment entries, and hasAttachment is a server heuristic that ignores small decorative images, so a message whose only picture is embedded in its body can read hasAttachment:false. Read get_email (or get_thread with includeBodies) for the parts.';

// Shared by get_email and get_thread (#73).
const STRIP_QUOTED_DESC =
  'It catches the usual markers only: leading ">" runs (">>" too), an "On <date>, <someone> wrote:" line above one, an Outlook From:/Sent:/To:/Subject: block, and "-----Original Message-----"; anything else is left unchanged. ' +
  '`quotedBytesStripped` is how many bytes went, and 0 means the body is whole; `quotedStripSkipped` means there was no text body (bodyTextUnavailable says why). A bodyHtml returned beside it is not stripped. Not with raw. ' +
  'It can over-reach: a ">" may be a markdown quote or a shell prompt, a pasted header block cuts to the end of the message, and a forwarded message below "-----Original Message-----" is cut, leaving only the covering note. If quotedBytesStripped looks too large for the message, re-read without the flag.';

const TARGET_MAILBOX_PARAM_DESC = 'Destination mailbox. ' + MAILBOX_REF_FORMS;

// The membership-replacement warning shared by move_email and bulk_move.
//
// NOT an inventory of what writes mailboxIds whole-value: delete_email and bulk_delete do
// too (#123). This is the warning for the two tools where the caller NAMES a destination
// and an additive alternative exists, which is what makes it actionable. archive_email and
// send_draft's file-into-Sent both PATCH membership, so neither belongs here. The additive tool
// is a parameter because a bulk caller sent to the single-email tool would find it rejects
// their `emailIds`.
const membershipReplaceDesc = (additiveTool: 'add_labels' | 'bulk_add_labels') =>
  'This replaces the whole mailbox membership, removing every other label and folder. ' +
  `To keep them, use ${additiveTool} (it takes the Inbox and your own labels only), or archive_email to archive, which drops only the Inbox.`;

// Shared by delete_email and bulk_delete (#123).
const TRASH_REPLACES_MEMBERSHIP_DESC =
  ' This replaces the whole mailbox membership with Trash, so other labels are dropped and the Trash copy does not show what they were.';

// What the three contacts READ tools return.
const CONTACT_SHAPE_DESC =
  'Returns id, name, emails, phones, organization and notes, plus kind only when the card is not ' +
  'a person: no kind means an individual. A non-individual card (kind "group", "org" and others) ' +
  'is refused by update_contact and delete_contact. Each emails/phones entry is either a bare ' +
  'string or an {address, label} / {number, label} object, so handle both. verbose=true adds ' +
  'fields (see verbose); raw=true returns the JMAP cards, with kind on every card.';

const CONTACT_VERBOSE_PARAM_DESC =
  'Return each emails/phones entry whole (contexts, pref and the rest) and add addresses, ' +
  'photos, anniversaries, the links and onlineServices maps (URLs), and organizations, titles ' +
  'and notes as keyed maps (a title\'s organizationId is an organizations key); organization ' +
  'is still returned. kind then appears on every card, individuals included, so read its ' +
  'value. created, updated, note times and an anniversary\'s Timestamp date are strings in ' +
  'the configured zone with their offset.';

// The write tools state their success shape, because every one of them returns something a
// caller has to parse rather than a sentence.
const CONTACT_ECHO_DESC =
  'The echo is the original JMAP card in full, whatever verbose/raw say. It is not a restore: ' +
  'this server writes only a name, emails, phones, addresses and a note, so photos, titles, ' +
  'organizations, nicknames, URLs, anniversaries, group membership, uid and per-entry ' +
  'contexts/pref cannot be put back.';

const CONTACT_STATE_GUARD_DESC =
  ' Nothing is written if any contact in the account changed since the tool read the card ' +
  '(retry the call) or the server reports no state; the call fails saying so.';

// The tool catalog, at module scope so the CallTool handler can derive each tool's
// declared parameter set for the unknown-parameter guard (#11).
const TOOLS = [
      {
        name: 'list_mailboxes',
        // No `properties` projection parameter, deliberately (upstream has one): a narrowed
        // set that dropped id/name/role/parentId would silently break the path column and
        // every path-form lookup. A large-account trim would be a feature to design.
        description: 'List the mailboxes, each with name, path, role and counts. `path` is the "/"-separated location from the top (e.g. Archive/2026/Receipts), which any mailbox parameter accepts. raw=true output has no path.',
        inputSchema: {
          type: 'object',
          properties: {
            parent: {
              type: 'string',
              description: LIST_PARENT_PARAM_DESC,
            },
            topLevelOnly: {
              type: ['boolean', 'string'],
              description: lenientBool('List only the mailboxes with no parent, so not the Inbox\'s children (parent:"inbox" lists those). Not with parent.'),
            },
            verbose: {
              type: ['boolean', 'string'],
              description: lenientBool('Add the other JMAP mailbox fields (sortOrder, isSubscribed, myRights...).'),
            },
            raw: {
              type: ['boolean', 'string'],
              description: lenientBool('Return original JMAP response instead of simplified format'),
            },
          },
        },
      },
      {
        name: 'create_mailbox',
        description: 'Create a mailbox (a Fastmail folder, which is also what a label is). Returns it with its name, path, role and counts, ready to use as a destination or label.',
        inputSchema: {
          type: 'object',
          properties: {
            name: {
              type: 'string',
              description: 'A single leaf name such as "Receipts", without "/"; nest it with parent.',
            },
            parent: {
              type: 'string',
              description: CREATE_PARENT_PARAM_DESC,
            },
            verbose: {
              type: ['boolean', 'string'],
              description: lenientBool('Add the other JMAP mailbox fields (sortOrder, isSubscribed, myRights...).'),
            },
            raw: {
              type: ['boolean', 'string'],
              description: lenientBool('Return original JMAP response instead of simplified format'),
            },
          },
          required: ['name'],
        },
      },
      {
        name: 'delete_mailbox',
        description:
          'Delete one empty mailbox (a folder or label) with no children and no role; mail is never deleted. Returns {deleted, deletedMailbox}: the id and the JMAP mailbox as it was. ' +
          'Refused, saying why: a role mailbox, one the account may not delete, one holding mail or with children, and a reference that is one mailbox\'s id and another\'s name, role or path. ' +
          'create_mailbox with the echo\'s name and its parentId as parent rebuilds the name and place only: a new id, and no sortOrder, isSubscribed, per-folder settings or references by id. ' +
          'If the mailboxes changed since the tool read them (new mail arriving counts), nothing is deleted; retry. A warning says so if the server destroyed the mailbox while it held mail or had a role.',
        inputSchema: {
          type: 'object',
          properties: {
            mailbox: {
              type: 'string',
              description: DELETE_MAILBOX_PARAM_DESC,
            },
          },
          required: ['mailbox'],
        },
      },
      {
        name: 'list_emails',
        description: 'List recent emails across all mailboxes, or one via mailbox. Trash and Spam are excluded by default (includeTrash/includeSpam bring them in) and drafts are included (excludeDrafts drops them); mailbox searches exactly that mailbox, Trash or Spam included, with no default exclusion. ' + SOLELY_IN_CAVEAT + ' "All mailboxes" means every folder but Trash and Spam, so Sent copies, drafts and custom folders come back beside received mail: pass mailbox:"inbox" for delivered mail only. isUnread, isPinned, isAnswered and isForwarded narrow the results, ANDed with mailbox and the default exclusion, so the withheld-count note counts only matching mail. ' + MEMO_FIELD_DESC + ' ' + KEYWORD_MARK_CAVEAT + ' ' + SCOPE_RELIABILITY_CONTRACT + ' To intersect or exclude several mailboxes, use search_emails with no query. Newest first by default; sortBy and ascending change the order. Returns metadata and preview, no bodies: get_email reads a body, and raw=true returns the JMAP objects. date is local time with a UTC offset (e.g. 2026-03-02T08:00:00+10:00); raw=true gives JMAP\'s UTC. ' + LIST_SENT_AT_DESC + ' ' + LOCATION_FIELDS_DESC + ' ' + PREVIEW_SIZE_DESC + ' ' + COMPACT_ATTACHMENT_DESC + ' ' + FIELDS_TOOL_DESC + ' ' + POSITION_TOOL_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            mailbox: {
              type: 'string',
              description: MAILBOX_PARAM_DESC,
            },
            limit: {
              type: ['number', 'string'],
              description: 'Maximum number of emails to return (default: 20, max: 100)',
              default: 20,
            },
            position: positionSchemaProperty(),
            ascending: {
              type: ['boolean', 'string'],
              description: ASCENDING_DESC,
            },
            sortBy: {
              type: 'string',
              enum: [...EMAIL_SORT_VALUES],
              description: SORT_BY_DESC,
            },
            isUnread: {
              type: ['boolean', 'string'],
              description: IS_UNREAD_DESC,
            },
            isPinned: {
              type: ['boolean', 'string'],
              description: IS_PINNED_DESC,
            },
            isAnswered: {
              type: ['boolean', 'string'],
              description: IS_ANSWERED_DESC,
            },
            isForwarded: {
              type: ['boolean', 'string'],
              description: IS_FORWARDED_DESC,
            },
            excludeDrafts: {
              type: ['boolean', 'string'],
              description: EXCLUDE_DRAFTS_DESC,
            },
            includeTrash: {
              type: ['boolean', 'string'],
              description: INCLUDE_TRASH_DESC,
            },
            includeSpam: {
              type: ['boolean', 'string'],
              description: INCLUDE_SPAM_DESC,
            },
            fields: fieldsSchemaProperty(FIELDS_LIST_DESC),
            raw: {
              type: ['boolean', 'string'],
              description: lenientBool('Return original JMAP response instead of simplified format'),
            },
          },
        },
      },
      {
        name: 'get_email',
        description: 'Get one email by ID, with its plain-text body; the HTML is left out and bodyHtmlSize gives its size in bytes. A message with no non-empty plain-text body is read as its HTML converted to text, links kept as "text [address]", and flagged bodyTextFromHtml:true; fields:["bodyHtml"] returns the original. When no bodyText can be returned, bodyTextUnavailable says why. A draft is never converted: an HTML-only draft returns its HTML as bodyHtml. verbose=true adds the HTML body, which can be very large; raw=true returns the JMAP object. ' + MEMO_FIELD_DESC + ' stripQuoted drops quoted reply history from bodyText. date is local time with a UTC offset (e.g. 2026-03-02T08:00:00+10:00); raw=true gives JMAP\'s UTC. ' + SENT_AT_DESC + ' ' + LOCATION_FIELDS_DESC + ' ' + UNION_SCOPE_DESC + ' ' + INLINE_PAIR_DESC + ' ' + MINTED_CID_NONDURABILITY +
          ' Reading a draft also returns bodyHash, which edit_draft needs to write or clear its body. This is the only read that issues one (draft_email\'s result and a body edit\'s result carry one too); get_thread never does, and raw:true returns neither field. When it cannot be issued, bodyHashWithheld says why, never silence. Two reasons name the read to make, because this one did not show the whole body: a read that left out a body part the draft carries (a default read of a draft with text and HTML parts among them: read fields:["bodyText","bodyHtml","bodyHash"] or verbose:true), and stripQuoted:true. The others say to recreate the draft, since no hash could be spent on it: a part returned truncated or with an encoding problem, a body part no read returns, or two parts of one text type in a list. ' +
          FIELDS_TOOL_DESC + ' Here fields:["bodyHtml"] returns the HTML body alone, the way to read a large HTML draft within the output limit. A projection naming a body field or bodyHash brings bodyHash or bodyHashWithheld along; on a draft this server wrote, which stores a text part beside its HTML, fields:["bodyHtml"] withholds the hash and names the read to make.',
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'ID of the email to retrieve',
            },
            verbose: {
              type: ['boolean', 'string'],
              description: lenientBool('Include the HTML body. It can run past 50K characters on a marketing or rich email, so use it only when you need the HTML.'),
            },
            fields: fieldsSchemaProperty(FIELDS_BODY_SIGNALS_DESC),
            stripQuoted: {
              type: ['boolean', 'string'],
              description: lenientBool('Remove quoted reply history from bodyText (one converted from HTML included), for a message deep in a long thread; off by default. ' + STRIP_QUOTED_DESC),
            },
            raw: {
              type: ['boolean', 'string'],
              description: lenientBool('Return original JMAP response instead of simplified format'),
            },
          },
          required: ['emailId'],
        },
      },
      {
        name: 'draft_email',
        description: 'Compose a draft: a new message, a reply or a forward (see mode); the only tool that composes one. It always saves a draft and never sends: review it, then send it with send_draft. (A calendar write can also make the server email an event\'s attendees from this account; see `notify` on the calendar write tools.) ' +
          'Nothing is placed without its token: {{signature}} places the sign-off, {{quote}} a reply\'s history and {{forward}} a forward\'s, so a reply without {{quote}} is stored without the conversation (the result says so). Each mode takes only its own history token. ' + SIGNATURE_IS_SIGN_OFF_DESC +
          ' Tokens expand once, at write: the stored draft is the finished message and holds no token. A block goes at the token\'s exact position with nothing added around it, so the spacing is yours. The canonical shape puts the sign-off above the history with one blank line (text) or one empty block (HTML) between, e.g. a reply htmlBody "<p>Agreed, Friday works.</p><div>{{signature}}</div><div><br></div>{{quote}}"; a forward is the same with {{forward}}, and a new message ends at the signature. ' + JOIN_RESULT_DESC +
          ' The result carries bodyHash for edit_draft, or bodyHashWithheld saying why not. ' +
          'Put tokens between elements: the scan is raw text, so a token inside an attribute, comment or non-text element expands there. Put each token in both parts, or supply one part: an htmlBody alone gets a text alternative derived from it, a textBody alone ships no HTML. {{ quote }} with inner spaces is the token, and {quote} with single braces is plain text; a near-miss spelling or a repeated token is refused. To write the braces as text, escape them ("\\\\{{" in JSON); the backslash is consumed only before signature, quote or forward. A stripQuoted read of a forward hides any prose placed below {{forward}}; below {{quote}} it survives. ' +
          'A reply is reply-all by default and also carries the original\'s Bcc; naming to or cc turns both carries off (see to, cc and bcc). The result reports the to, cc and bcc stored. ' +
          'On send, send_draft marks exactly the copy given as originalEmailId answered or forwarded; a forward of an original with no usable Message-ID cannot be marked, and the result says so. ' +
          'Quoted and forwarded HTML is sanitised (scripts, styles and event handlers removed; remote images kept) and re-sent under your From. Images the original displayed are re-sent to this draft\'s recipients, so a reply or forward can send image data you never attached. ' + CARRIED_IMAGE_BOUND_DESC +
          ' They ride in the block only when htmlBody is non-blank and holds the history token; otherwise a reply drops them and a forward attaches them (not with includeOriginalAttachments:false), and the result says how many. Omit {{quote}} and nothing of the original is re-sent. To embed an image of your own, give an attachments item a cid. An identity signature showing an embedded (cid:) image is refused in an html body unless an attachments item supplies that cid.',
        inputSchema: {
          type: 'object',
          properties: {
            mode: {
              type: 'string',
              enum: ['new', 'reply', 'forward'],
              description: 'Required, with no default. "new": a fresh message, no history token. "reply": threads against originalEmailId (In-Reply-To/References, "Re: " subject, reply-all recipients) and takes {{quote}}. "forward": a new conversation carrying originalEmailId and its attachments, recorded in X-Forwarded-Message-Id; needs `to`, and takes {{forward}} or asAttachment.',
            },
            originalEmailId: {
              type: 'string',
              description: 'mode:\'reply\' and mode:\'forward\' only, and required on both: the ID of the message being replied to or forwarded. Refused on mode:\'new\'.',
            },
            to: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'Recipients. Required on a forward. On a reply it defaults to the original\'s Reply-To, else its From, and naming to turns reply-all off: no cc or Bcc is carried, so pass it to answer one person and omit it to answer everyone. On every recipient field here an empty value ([] or "") counts as omitted. Each entry is "Name <email>" or a bare address.' + RECIPIENT_SPLIT_DESC + LENIENT_LIST_DESC + RECIPIENT_LIST_STRICT_DESC,
            },
            cc: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'CC. On a reply it defaults to reply-all: the original\'s To and CC, minus your own identities and anyone already in to, deduplicated, and left out when nobody remains. That default runs only when you name neither to nor cc; naming cc turns off the cc and Bcc carry, while an absent to still defaults. Entries, accepted forms and an empty value as `to`.' + LENIENT_LIST_DESC,
            },
            bcc: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'BCC. On a reply it defaults to the original\'s own Bcc list, whole and in order (your identities and anyone in to or cc are not removed), whenever the original carries a Bcc header, wherever it came from. Received mail normally has none, so this is usually your own sent copy: read the BCC the result reports. That default runs only when you name neither to nor cc; naming bcc replaces the carried list and leaves the to and cc defaults running. Entries, accepted forms and an empty value as `to`.' + LENIENT_LIST_DESC,
            },
            from: {
              type: 'string',
              description: 'Sender; defaults to the account\'s primary address. A bare address or "Name <email>": the address must match one of your verified identities, and it picks whose signature {{signature}} expands to. The name is not checked and is written as given; without one, the identity\'s configured name is used. A wildcard identity ("*@example.com") cannot send as its pattern: passing the pattern is refused, and so is omitting from when the default identity is a wildcard. Name a concrete address in its domain, which the wildcard still verifies and signs; give your own display name too, or every address in the domain carries its one configured name.',
            },
            replyTo: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'Reply-To addresses (replies go here instead of to the sender). Entries, accepted forms and an empty value as `to`.' + LENIENT_LIST_DESC,
            },
            mailbox: {
              type: 'string',
              description: 'mode:\'new\' only. ' + DRAFT_MAILBOX_PARAM_DESC,
            },
            subject: {
              type: 'string',
              description: 'Optional. A reply inherits "Re: <original subject>" and a forward "Fwd: <original subject>", never doubled ("Re[2]:" and "RE :" count as prefixed); a blank one counts as omitted. A changed subject detaches the draft from its conversation in the Fastmail UI until it is sent; recipients still thread. A mode:\'new\' subject starting "Re:", "Fwd:" or "Fw:" is stored as written with a note, since mode:\'new\' writes no threading headers: use reply or forward with originalEmailId, or pass inReplyTo/references (which silences the note).',
            },
            textBody: {
              type: 'string',
              description: 'Plain-text body, for a plain message or as your own text alternative beside htmlBody. A CDATA section is refused.',
            },
            htmlBody: {
              type: 'string',
              description: 'HTML body, the preferred format; given both, clients render this one. Given alone, a text alternative is derived from the expanded HTML: an image gives its alt text, an embedded (cid:) one with none gives "[image]", a remote one with none gives nothing. Only a non-blank htmlBody holding the history token carries the original\'s images in the block. Pass real markup: an entirely HTML-escaped body, or a CDATA section, is refused.',
            },
            inReplyTo: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'mode:\'new\' only: Message-IDs to reply to, for a message not in this account (mode:\'reply\' sets them itself).' + LENIENT_LIST_DESC + ' ' + THREAD_SPLINTER_DESC,
            },
            references: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'mode:\'new\' only: Message-IDs for the References header (mode:\'reply\' sets them itself). The threading hazard under inReplyTo applies here too.' + LENIENT_LIST_DESC,
            },
            asAttachment: {
              type: ['boolean', 'string'],
              description: lenientBool('mode:\'forward\' only: attach the original whole, byte for byte, as a .eml instead of inline (default false). It exposes the full headers: the Received chain, authentication results and, for a message from Sent, any Bcc recipients, which an inline forward would not. Use it instead of {{forward}}, not with it. With no body of yours, "Forwarded message attached." is written.'),
            },
            includeOriginalAttachments: {
              type: ['boolean', 'string'],
              description: lenientBool('mode:\'forward\' only: carry the original\'s regular attachments (default true; with asAttachment they ride inside the .eml). Images the forwarded block displays are carried regardless.'),
            },
            attachments: attachmentsSchemaProperty(false, "New attachments to add (a forward carries the original's own; see includeOriginalAttachments). "),
          },
          required: ['mode'],
        },
      },
      {
        name: 'edit_draft',
        description: 'Edit a draft. Only the fields you pass change; an empty value is refused, so name a field in clearFields to clear it (a cleared draft may not be sendable). ' +
          'The body you supply is stored exactly as written: nothing is appended, removed or recognised in it. To keep a reply\'s quote or a forward\'s block, hand the whole body back with your edits made in it; a body sent without the quote drops it, with no warning. bodyEdits changes part of the body without handing the rest back. The one exception is expandSignature:true. A mistyped {{...}} token is stored as written, braces showing, and noted, not refused (see expandSignature). ' +
          'An edit that writes or clears a body needs bodyHash, which proves your copy is current; a wrong or missing one is refused. Metadata-only edits (subject, recipients, attachments) need none and leave the bodies alone, though an attachment edit can make a hash you hold stale: the next body edit is then refused, and you re-read. ' +
          'The text body is a fallback of the HTML: an htmlBody-only edit regenerates it, discarding a custom textBody (the result says so); a textBody-only edit, or clearing textBody, while htmlBody exists is refused; clearing htmlBody makes the draft plain text, and htmlBody on a text-only draft makes it HTML. A forward draft stays one through every edit (see clearFields). ' +
          'Each edit creates a replacement draft with a new id and destroys the old one, as the Fastmail web app does. The replaced draft is not recoverable: nothing goes to Trash, so a body you replace is gone. Threading headers, attachments and keywords carry over. A draft filed outside Drafts is edited in place there; one in Trash is refused. ' +
          'A body edit\'s result gives the saved body sizes, noting a text part derived from the html, and the bodyHash for your next edit. When it withholds the hash it says why: re-read after an edit whose body is text derived from html or whose read-back failed; recreate the draft when its body is one no hash can be spent on (a part flagged truncated or with an encoding problem, a body part no read returns, or two parts of one text type in a list). ' +
          'Embedded (cid:) images: one the edited body still displays keeps its identifier; one it no longer displays is removed if this server put it there, and otherwise becomes a regular attachment; the result says what stays embedded. A body part that is neither text nor a carriable image, audio, video or message, or two interleaved parts of one text type, cannot be rebuilt and is refused: recreate the draft.',
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: "The ID of the draft email to edit (this draft's own id).",
            },
            to: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'Replacement recipients. Each entry is "Name <email>" or a bare address.' + RECIPIENT_SPLIT_DESC + LENIENT_LIST_DESC + RECIPIENT_LIST_STRICT_DESC,
            },
            cc: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'Replacement CC. Entries and accepted forms as `to`.' + LENIENT_LIST_DESC,
            },
            bcc: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'Replacement BCC. Entries and accepted forms as `to`.' + LENIENT_LIST_DESC,
            },
            from: {
              type: 'string',
              description: 'Replacement sender: a bare address or "Name <email>", the address matching one of your verified identities (the name is not checked). A name you write wins; a bare address keeps the draft\'s stored name, or, for an address the draft holds no name for, writes that identity\'s. A display name can be replaced, never removed. Omitting from keeps the draft\'s address and its name (or writes that identity\'s name where the draft holds none), wildcard identity or not; only a draft with no From while the default identity is a wildcard ("*@example.com") is refused, and so is passing the pattern itself: give a concrete address in its domain.',
            },
            subject: {
              type: 'string',
              description: 'Replacement subject. A "Re:", "Fwd:" or "Fw:" subject on a draft with no threading headers draws a note: an edit cannot add them, so to thread, compose a new draft with draft_email in reply or forward mode and delete this one.',
            },
            textBody: {
              type: 'string',
              description: 'Replacement plain-text body, stored exactly as written: on a text-only reply or forward it replaces the quoted original unless you include it. Needs bodyHash. A CDATA section is refused.',
            },
            htmlBody: {
              type: 'string',
              description: 'Replacement HTML body, stored exactly as written: on a reply or forward it replaces the quoted original unless you include it, so hand back the whole body you read. Needs bodyHash. The text fallback derived from it uses each image\'s alt text, and \"[image]\" for an embedded one with none. Keep the draft\'s <img src=\"cid:...\"> references to keep those images showing, and never invent one. Pass real markup: an entirely HTML-escaped body, or a CDATA section, is refused.',
            },
            bodyEdits: {
              type: ['array', 'string'],
              items: {
                type: 'object',
                properties: {
                  find: { type: 'string', description: 'Required. The exact text to replace, as the stored body holds it; must occur exactly once. Never trimmed.' },
                  replace: { type: 'string', description: 'Required. What to put in its place, stored as written; an empty string deletes the match.' },
                },
                required: ['find', 'replace'],
              },
              description: "Change part of the body without handing the rest back: exact find/replace ops on the stored body (the HTML if the draft has one, markup and entities such as &amp; included, else the text), each find located before anything is replaced. Each find is matched raw and must occur exactly once; no match, several, an empty find or overlapping finds are refused. Everything outside the matches is kept byte for byte, quoted history and embedded images included; an html draft's text fallback is regenerated, and a replace that drops a cid: reference counts as a body edit dropping it. Not with htmlBody, textBody or clearing either. Needs bodyHash. Under expandSignature:true only a {{signature}} in a replace expands. The result reports each op's offset and matched and replacement sizes (UTF-16 code units)." + LENIENT_OBJECT_LIST_DESC,
            },
            bodyHash: {
              type: 'string',
              description: "Proof that your copy of the body is current: the `bodyHash` from get_email, or from the draft_email or edit_draft result that saved this draft. Required on an edit that writes or clears a body or applies bodyEdits; ignored otherwise. It guards against lost updates only: it passes an edit that replaces the whole body. When get_email withholds it because no edit can be made against this body, recreate the draft.",
            },
            replyTo: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'Replacement Reply-To addresses (replies go here instead of to the sender). Entries and accepted forms as `to`.' + LENIENT_LIST_DESC,
            },
            expandSignature: {
              type: ['boolean', 'string'],
              description: lenientBool("Expand a {{signature}} in the body this edit writes, or in a bodyEdits replace, into the identity's sign-off. Off by default: without it the body is stored character for character, {{signature}} included, so a placeholder planted in quoted text never triggers a rewrite. " + SIGNATURE_IS_SIGN_OFF_DESC + " Put it where your message ends: canonically above the history you hand back, with one blank line (text) or one empty block (HTML) between, e.g. htmlBody \"<p>Agreed, Friday works.</p><div>{{signature}}</div><div><br></div>\" then the quoted original. The block goes at the token with nothing added around it, so the spacing is yours. " + JOIN_RESULT_DESC + " With true, no {{signature}}, or the same token twice in a part, is refused; put it in both parts, or supply one (an htmlBody alone gets a derived text part, a textBody alone ships no HTML). A signature showing an embedded (cid:) image is refused in an html body unless an attachments item supplies that cid. {{quote}} and {{forward}} never expand here: they are stored as typed. A near-miss ({{Signature}}, {{{signature}}}) or a {{...}} naming no token ({{sig}}) is stored as written, braces showing, and noted rather than refused, flagged or not. Notes name only what this edit added: anything the stored body already held passes in silence, and each spelling is named once per edit. To store the braces as text under this flag, escape them (\"\\\\{{\" in JSON): the backslash is consumed and a bare {{signature}} stored, which expands again only on a later flagged edit; an escaped {{quote}} or {{forward}} keeps its backslash. Unflagged, an escape is stored as written, backslash included."),
            },
            attachments: attachmentsSchemaProperty(true),
            removeAttachments: {
              // A type union rather than a `oneOf`: the form a simple validator is likeliest
              // to read, which is the point of declaring the string form at all.
              type: ['array', 'string'],
              items: { type: 'string' },
              description: LENIENT_LIST_DESC.trimStart() + " Attachments to remove, by blobId (from get_email_attachments) or unique name, images embedded in the body included. Removing an image the surviving body still displays is refused: drop its <img> in the same call. A string splits on every comma, so a name holding one must go in an array.",
            },
            clearFields: {
              // The `enum` stays in `items`, not on the property: `items` constrains ARRAY
              // instances only, so the string form passes through to validateClearFields,
              // which raises the same named rejection over the coerced array.
              type: ['array', 'string'],
              items: { type: 'string', enum: ['to', 'cc', 'bcc', 'replyTo', 'subject', 'textBody', 'htmlBody', 'attachments', 'forwardedMessageId'] },
              description: LENIENT_LIST_DESC.trimStart() + " Fields to clear: to, cc, bcc, replyTo, subject, textBody, htmlBody, attachments, forwardedMessageId (not from), none also passed as a value. Clearing a body needs bodyHash. attachments takes off every part, embedded images included, and is refused while the surviving body still shows one. forwardedMessageId de-forwards the draft, so send_draft will not mark the original forwarded (on a forward draft its recorded sourceEmailId goes too); it leaves the forwarded block in the body, and deleting that block alone does not de-forward.",
            },
          },
          required: ['emailId'],
        },
      },
      {
        name: 'send_draft',
        description: 'Send an existing draft. This is the only tool that sends a composed message; a calendar write can also make the server email an event\'s attendees or organizer (an invitation, an update, a cancellation or a reply), see `notify` on create_calendar_event, update_calendar_event and delete_calendar_event. The draft needs recipients and a From that is a real address, not a wildcard pattern ("*@example.com"); edit it with an explicit from first. ' +
          'It must be in the Drafts folder: a draft moved anywhere else is refused, saying where it is; move it back with move_email. A draft in Drafts that also carries a label sends and keeps the label: the send swaps Drafts for Sent and leaves every other label and any Inbox membership. Drafts and Sent are found by role, not name; with either missing it refuses before sending, as it does for a draft whose filing cannot be read. ' +
          'The draft keyword is removed after sending. An HTML-only draft sends as-is; a blank body part anywhere in the draft is refused. ' +
          'Sending a reply (In-Reply-To) marks its original answered and read, and sending a forward (X-Forwarded-Message-Id) marks it forwarded and read. A draft from draft_email\'s reply or forward mode marks exactly the copy it was composed from; otherwise the original is found by Message-ID, best-effort, and the result says whether it was marked and, if not, why. A draft with neither header marks nothing. The result also counts the embedded (cid:) images sent; it never refuses a draft over them.',
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'The ID of the draft email to send',
            },
          },
          required: ['emailId'],
        },
      },
      {
        name: 'search_emails',
        // A new search filter is a parameter on this tool, not a new search tool.
        description: 'Search emails by free text (query) and filters, all combined with AND. query is optional: with none, this returns recent mail matching the other filters. Trash and Spam are excluded by default (deleted mail lives in Trash; includeTrash/includeSpam bring them in) and drafts are included. mailbox searches exactly that mailbox, Trash or Spam included, with no default exclusion; requiredMailboxes and excludeMailboxes scope across several. ' + SOLELY_IN_CAVEAT + ' ' + MEMO_FIELD_DESC + ' ' + KEYWORD_MARK_CAVEAT + ' ' + SEARCH_SCOPE_RELIABILITY_CONTRACT + ' Newest first by default; sortBy and ascending change the order. Returns metadata and preview, no bodies: get_email reads a body, and raw=true returns the JMAP objects. date is local time with a UTC offset; raw=true gives JMAP\'s UTC. ' + LIST_SENT_AT_DESC + ' ' + LOCATION_FIELDS_DESC + ' ' + PREVIEW_SIZE_DESC + ' ' + COMPACT_ATTACHMENT_DESC + ' ' + FIELDS_TOOL_DESC + ' ' + POSITION_TOOL_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            query: {
              type: 'string',
              description: 'Free text matched across subject, body and participants. Operator syntax ("from:", "subject:", AND/OR) is matched literally, not parsed; use the from/to/cc/bcc/subject parameters for those.',
            },
            from: {
              type: 'string',
              description: 'Filter by sender email',
            },
            to: {
              type: 'string',
              description: 'Filter by recipient (To) email',
            },
            cc: {
              type: 'string',
              description: 'Filter by Cc email (mail where this address is cc\'d)',
            },
            bcc: {
              type: 'string',
              description: 'Filter by Bcc email',
            },
            subject: {
              type: 'string',
              description: 'Filter by subject',
            },
            hasAttachment: {
              type: ['boolean', 'string'],
              description: lenientBool('Filter on the server\'s hasAttachment property, the same heuristic the results show, not a count of parts: a message whose only image is a small embedded one (a signature logo) is filtered out by true. No filter finds embedded images; read candidates with get_email and check their attachment entries.'),
            },
            isUnread: {
              type: ['boolean', 'string'],
              description: IS_UNREAD_DESC,
            },
            isPinned: {
              type: ['boolean', 'string'],
              description: IS_PINNED_DESC,
            },
            isAnswered: {
              type: ['boolean', 'string'],
              description: IS_ANSWERED_DESC,
            },
            isForwarded: {
              type: ['boolean', 'string'],
              description: IS_FORWARDED_DESC,
            },
            mailbox: {
              type: 'string',
              description: SEARCH_MAILBOX_PARAM_DESC,
            },
            // Read through coerceStringArrayStrict: on an argument that narrows what a call
            // touches, the plain coercer's silent drop would widen the search (#98).
            requiredMailboxes: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: REQUIRED_MAILBOXES_PARAM_DESC + LENIENT_LIST_DESC + MAILBOX_LIST_COMMA_DESC,
            },
            excludeMailboxes: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: EXCLUDE_MAILBOXES_PARAM_DESC + LENIENT_LIST_DESC + MAILBOX_LIST_COMMA_DESC,
            },
            after: {
              type: 'string',
              description: `Only mail received at or after this. A date ("2026-07-20"), a datetime ("2026-07-20T14:30:00Z", or with an offset such as +01:00) or a relative date, and nothing else. A date means midnight at its start in the configured zone (${CONFIGURED_TIMEZONE}; FASTMAIL_TIMEZONE), so the whole local day is included; a datetime with no Z or offset is read in that zone too. ${RELATIVE_DATE_PARAM_DESC} An empty string is refused; omit it for no start bound.`,
            },
            before: {
              type: 'string',
              description: `Only mail received before this (exclusive). Forms, zone and relative dates as after. A date means midnight at its start, so that whole local day is excluded: pass the next date to include it. An empty string is refused; omit it for no end bound.`,
            },
            limit: {
              type: ['number', 'string'],
              description: 'Maximum number of results (default: 20, max: 100)',
              default: 20,
            },
            position: positionSchemaProperty(),
            ascending: {
              type: ['boolean', 'string'],
              description: ASCENDING_DESC,
            },
            sortBy: {
              type: 'string',
              enum: [...EMAIL_SORT_VALUES],
              description: SORT_BY_DESC,
            },
            excludeDrafts: {
              type: ['boolean', 'string'],
              description: EXCLUDE_DRAFTS_DESC,
            },
            includeTrash: {
              type: ['boolean', 'string'],
              description: INCLUDE_TRASH_DESC,
            },
            includeSpam: {
              type: ['boolean', 'string'],
              description: INCLUDE_SPAM_DESC,
            },
            fields: fieldsSchemaProperty(FIELDS_LIST_DESC),
            raw: {
              type: ['boolean', 'string'],
              description: lenientBool('Return original JMAP response instead of simplified format'),
            },
          },
        },
      },
      {
        name: 'list_contacts',
        description: 'List contacts, ordered by first name and then surname (see position). ' + CONTACT_SHAPE_DESC + ' ' + POSITION_TOOL_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            limit: {
              type: ['number', 'string'],
              description: 'Most contacts to return (default: 20, max: 100). A larger value is quietly cut to 100; read on with position.',
              default: 20,
            },
            position: {
              type: ['number', 'string'],
              description: CONTACT_POSITION_PARAM_DESC,
            },
            verbose: {
              type: ['boolean', 'string'],
              description: lenientBool(CONTACT_VERBOSE_PARAM_DESC),
            },
            raw: {
              type: ['boolean', 'string'],
              description: lenientBool('Return original JMAP response instead of simplified format'),
            },
          },
        },
      },
      {
        name: 'get_contact',
        description: 'Get one contact by ID. ' + CONTACT_SHAPE_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            contactId: {
              type: 'string',
              description: 'ID of the contact to retrieve',
            },
            verbose: {
              type: ['boolean', 'string'],
              description: lenientBool(CONTACT_VERBOSE_PARAM_DESC),
            },
            raw: {
              type: ['boolean', 'string'],
              description: lenientBool('Return original JMAP response instead of simplified format'),
            },
          },
          required: ['contactId'],
        },
      },
      {
        name: 'search_contacts',
        description: 'Search contacts by name or email, ordered by first name and then surname (see position). ' + CONTACT_SHAPE_DESC + ' ' + POSITION_TOOL_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            query: {
              type: 'string',
              description: 'Search query string',
            },
            limit: {
              type: ['number', 'string'],
              description: 'Most results to return (default: 20, max: 100). A larger value is quietly cut to 100; read on with position.',
              default: 20,
            },
            position: {
              type: ['number', 'string'],
              description: CONTACT_POSITION_PARAM_DESC,
            },
            verbose: {
              type: ['boolean', 'string'],
              description: lenientBool(CONTACT_VERBOSE_PARAM_DESC),
            },
            raw: {
              type: ['boolean', 'string'],
              description: lenientBool('Return original JMAP response instead of simplified format'),
            },
          },
          required: ['query'],
        },
      },
      {
        name: 'create_contact',
        description: 'Create a contact; it needs a name or at least one email. Returns the card read back after the write, simplified unless verbose/raw say otherwise. If only that read-back fails, the result is the id with a note: the contact exists, so do not create it again. An empty array or blank string in any field is refused: omit the field instead.',
        inputSchema: {
          type: 'object',
          properties: {
            name: {
              type: ['object', 'string'],
              description: 'The contact\'s name: a full-name string ("Ada Lovelace"), or an object {given?, surname?, full?}. Required unless at least one email is given.',
              properties: {
                given: { type: 'string', description: 'Given (first) name.' },
                surname: { type: 'string', description: 'Surname (family name).' },
                full: { type: 'string', description: 'The whole name as one string.' },
              },
            },
            emails: {
              type: ['array', 'string'],
              items: {
                type: ['object', 'string'],
                properties: {
                  address: { type: 'string', description: 'The email address.' },
                  label: { type: 'string', description: 'What this address is for, e.g. "work" or "home".' },
                },
              },
              description: 'Email addresses, each a bare address or {address, label?}, none repeated.' + LENIENT_OBJECT_LIST_DESC,
            },
            phones: {
              type: ['array', 'string'],
              items: {
                type: ['object', 'string'],
                properties: {
                  number: { type: 'string', description: 'The phone number.' },
                  label: { type: 'string', description: 'What this number is for, e.g. "mobile" or "work".' },
                },
              },
              description: 'Phone numbers, each a bare number or {number, label?}, none repeated.' + LENIENT_OBJECT_LIST_DESC,
            },
            addresses: {
              type: ['array', 'string'],
              items: {
                type: 'object',
                properties: {
                  full: { type: 'string', description: 'The whole postal address as one string.' },
                  label: { type: 'string', description: 'What this address is for, e.g. "home".' },
                },
              },
              description: 'Postal addresses, as {full, label?} objects only.' + LENIENT_OBJECT_LIST_DESC,
            },
            notes: {
              type: 'string',
              description: 'A free-text note on the contact.',
            },
            addressBookId: {
              type: 'string',
              description: 'Address book to create the contact in. Omit to let the server use the account default.',
            },
            verbose: {
              type: ['boolean', 'string'],
              description: lenientBool(CONTACT_VERBOSE_PARAM_DESC),
            },
            raw: {
              type: ['boolean', 'string'],
              description: lenientBool('Return the original JMAP card instead of the simplified format'),
            },
          },
        },
      },
      {
        name: 'update_contact',
        description:
          'Update a contact, merging rather than overwriting: only the fields you pass change, and emails/phones entries keep the hidden fields of the stored entries they match. Returns {contact, previousCard}: the updated card (verbose/raw apply) and the card as it stood before. ' +
          CONTACT_ECHO_DESC +
          CONTACT_STATE_GUARD_DESC +
          ' A card whose kind is not individual (a group, an org, a location...) is refused. An empty array or blank string is refused: use clearFields.',
        inputSchema: {
          type: 'object',
          properties: {
            contactId: {
              type: 'string',
              description: 'ID of the contact to update',
            },
            name: {
              type: ['object', 'string'],
              description: 'New name, merged into the stored one: a string sets the full name and keeps the stored given/surname; {given?, surname?, full?} changes only the parts it names. Cannot be cleared.',
              properties: {
                given: { type: 'string', description: 'Given (first) name.' },
                surname: { type: 'string', description: 'Surname (family name).' },
                full: { type: 'string', description: 'The whole name as one string.' },
              },
            },
            emails: {
              type: ['array', 'string'],
              items: {
                type: ['object', 'string'],
                properties: {
                  address: { type: 'string', description: 'The email address.' },
                  label: { type: 'string', description: 'What this address is for, e.g. "work" or "home".' },
                },
              },
              description: 'The full set of addresses the card should end with, each a bare address or {address, label?}, none repeated. An entry matching a stored address keeps its hidden fields (contexts, pref). A stored entry you could not have named (an empty address, a stored duplicate) is kept; to remove one, clear the array with clearFields, then write it again. A different label is written as the entry\'s `label` while any `contexts` set stays, so other apps may still show the old one; a label cannot be removed. Dropping a stored entry and adding a new one in the same call is refused, listing the dropped entries to resend (or see allowEntryReplace).' + LENIENT_OBJECT_LIST_DESC,
            },
            phones: {
              type: ['array', 'string'],
              items: {
                type: ['object', 'string'],
                properties: {
                  number: { type: 'string', description: 'The phone number.' },
                  label: { type: 'string', description: 'What this number is for, e.g. "mobile" or "work".' },
                },
              },
              description: 'The full set of numbers the card should end with, each a bare number or {number, label?}, none repeated; matched by number and merged exactly as `emails` is.' + LENIENT_OBJECT_LIST_DESC,
            },
            addresses: {
              type: ['array', 'string'],
              items: {
                type: 'object',
                properties: {
                  full: { type: 'string', description: 'The whole postal address as one string.' },
                  label: { type: 'string', description: 'What this address is for, e.g. "home".' },
                },
              },
              description: 'Postal addresses, as {full, label?} objects only. They replace the stored set: nothing merges, and any field the stored entries carried is lost.' + LENIENT_OBJECT_LIST_DESC,
            },
            notes: {
              type: 'string',
              description: 'Replacement note text. A card storing several notes is refused.',
            },
            clearFields: {
              type: ['array', 'string'],
              items: { type: 'string', enum: ['emails', 'phones', 'addresses', 'notes'] },
              description: 'Fields to empty: emails, phones, addresses, notes. Not also as a value in the same call.' + LENIENT_LIST_DESC,
            },
            allowEntryReplace: {
              type: ['boolean', 'string'],
              description: lenientBool('Go ahead with an emails/phones edit that both drops a stored entry and adds a new one. That one array is then rewritten from what you sent, losing hidden fields (contexts, pref); previousCard still has them. Another array that merges cleanly still merges, and keeps what it would have kept.'),
            },
            verbose: {
              type: ['boolean', 'string'],
              description: lenientBool(CONTACT_VERBOSE_PARAM_DESC + ' Applies to `contact` only.'),
            },
            raw: {
              type: ['boolean', 'string'],
              description: lenientBool('Return `contact` as the original JMAP card.'),
            },
          },
          required: ['contactId'],
        },
      },
      {
        name: 'delete_contact',
        description:
          'Delete a contact. Irreversible: a contact does not go to Trash. Returns {deleted, deletedCard}: the id, and the card as it stood just before, which is the only copy left. ' +
          CONTACT_ECHO_DESC +
          CONTACT_STATE_GUARD_DESC +
          ' A card whose kind is not individual (a group, an org, a location, a device, an application) is refused, since this server cannot create one.',
        inputSchema: {
          type: 'object',
          properties: {
            contactId: {
              type: 'string',
              description: 'ID of the contact to delete',
            },
          },
          required: ['contactId'],
        },
      },
      {
        name: 'list_calendars',
        description:
          'List all calendars. Task lists are left out; list_task_lists shows them. ' +
          'A collection in the calendar home that the server failed to describe cannot be a row, so it is named in a trailing "Note:" line containing "' + BROKEN_COLLECTION_PHRASE + '" and its path; match that phrase, not the whole line, whose opening counts the collections. The note does not say the collection was a calendar: treat the list as the calendars that answered. A list built while one was broken is never cached, so the next calendar call asks again. ' +
          'A healthy list is cached until the server restarts, so a calendar that breaks after it was built stays listed.',
        inputSchema: {
          type: 'object',
          properties: {},
        },
      },
      {
        name: 'list_calendar_events',
        description:
          'List events, one row per occurrence in the window (default: from the start of today in the configured zone for 31 days; one bound alone gets the other 31 days away; a trailing "Note:" line names the range searched). ' +
          'A repeating event is expanded: each occurrence is a row at its own dates, and every row of a series carries the series\' `id` and `url`. `recurrenceId` means start/end are that occurrence; `recurrenceRule`, `unparsedRecurrenceRule` or `recurrenceDates` means a series master at its original start, maybe years before the window, which the window filter never drops: check each `start`. `isRecurring` marks a series, and its absence means no repeat, except on an `unreadable` or `malformedStructure` row. ' + CALENDAR_RECURRENCE_RULE + ' ' +
          '`unreadable: true` marks an "Untitled" row with no dates, from a record with no readable event: its times, busy state and repeat are unknown. `malformedStructure: true` marks data that is not well formed, so a missing field may be unread; an all-day series the listing does not re-read can go unmarked (get_calendar_event marks it). Each adds a "Note:" line. ' +
          'Rows never carry `participants` or `organizer`, so a missing attendee list does not mean none: call get_calendar_event before any write to see who it can mail. ' +
          `${CALENDAR_READ_TIMES} A series' row gives an \`end\` in a second pass in its stored zone too early. On a row, a floating end beside a zoned start is on the start's zone, and an unresolvable stored zone is named as \`native: { timeZone }\` with no clock, the times converted by the calendar server. ` +
          '`transparency` appears only on an event that does not block time ("free", or a nonstandard stored token, verbatim); a row without it is busy, unless `unreadable` or `malformedStructure`. ' +
          'Rows are filtered exactly against the window: an event overlapping it by its listed times is returned, an all-day event judged by its local days and a floating event by its own clock in the configured zone. An empty result is not proof of a free day: see the dates-only series above and the broken collection below. ' +
          `A series with more than ${CALENDAR_MAX_OCCURRENCES_PER_SERIES} occurrences in the range fails the whole call, naming it; narrow the window. ` +
          'A discovery failure, or a calendar that fails when its events are read, fails the call. A collection broken in the calendar-home listing is left out and named in a trailing "Note:" line containing "' + BROKEN_COLLECTION_PHRASE + '" with its path; if it was a calendar, its events are missing from the rows and the total. A list built while one was broken is never cached. A collection this account cannot see leaves no trace.',
        inputSchema: {
          type: 'object',
          properties: {
            calendarId: {
              type: 'string',
              description: `Which calendar to read; omit it to read every calendar (an empty string is refused, not read as all). ${CALENDAR_ID_MATCHING_DESC}`,
            },
            startDate: {
              type: 'string',
              description:
                'Start of the window, inclusive. A date (2027-03-01) is local midnight in the configured zone (FASTMAIL_TIMEZONE, else this server\'s own), not UTC; a datetime with Z or an offset is that instant, and one with neither is local time. A relative date is the local date it names: today, yesterday, tomorrow, or a whole number then d, w, m or y (7d, 2w, 3m, 1y) counted back from today in the configured zone, + counting ahead (+7d); a month or year step clamps to the month\'s last day. A trailing "Note:" line gives what each relative bound resolved to. Other spellings and days a month does not have are refused, listing the accepted forms, and so is a startDate that does not resolve before endDate.',
            },
            endDate: {
              type: 'string',
              description:
                'End of the window, exclusive; the same forms as startDate. A date (or relative date) covers that whole local day (2027-03-10 runs to midnight starting the 11th), so one day is startDate and endDate on the same date; a datetime is taken literally as the exclusive end.',
            },
            limit: {
              type: ['number', 'string'],
              description: 'Maximum number of events to return (default: 50, max: 100); a larger value is reduced to 100.',
              default: 50,
            },
            position: {
              type: ['number', 'string'],
              description: '0-based offset into one earliest-first list across every calendar read. The summary states the total that matched, and a `nextPosition` to pass back here while more remain; it is absent after the last page. Each page re-reads every calendar, so an event added, moved or deleted between calls can repeat or skip a row at a page boundary. A whole number, 0 or more.',
            },
          },
        },
      },
      {
        name: 'get_calendar_event',
        description:
          'Get one calendar event by id, with its `organizer` and `participants`, which list_calendar_events does not return: call it before changing or deleting an event to see who the server can mail. A participant shown `silent: true` is not mailed; the write tools\' `notify` decides when the rest are. `malformedStructure: true` means the event\'s data is not well formed and the details shown may be incomplete. ' +
          'A repeating event comes back as the series master, unexpanded: `isRecurring` is set and start/end are the series\' original dates, not the next occurrence; list_calendar_events with a window gives the occurrences. A record holding only edited occurrences returns one of them with a `recurrenceId`. ' + CALENDAR_RECURRENCE_RULE + ' Its id is the series id: update_calendar_event, delete_calendar_event and respond_to_calendar_event take one with `occurrence` or all with `series`, and the first two `fromOccurrence`. ' +
          `${CALENDAR_READ_TIMES} \`unresolvedTimeZone\` names a zone this server cannot resolve that \`start\` is in: \`start\`, and \`end\` unless stored otherwise, are on that zone's clock, unconverted (\`unresolvedEndTimeZone\` for an \`end\` in another zone). ` +
          '`transparency` is always present: "busy" or "free", or a nonstandard stored token verbatim; a record that says nothing is reported "busy" by default. ' +
          '`reminders` lists each reminder as update_calendar_event takes it, { amount, unit, when } timed and { daysBefore, at } all-day: `default: true` marks one the calendar\'s default reminders supply, `unsupported: true` one this server cannot write, shown with its stored `trigger`. `usesDefaultReminders` says the event follows its calendar\'s defaults, which may be none. ' +
          'An id two calendars share returns the first copy (the one at the url, when a url is passed) and adds `otherCopies`, each with its calendar and `url`, and a "Note:" line; the write tools refuse that id, so pass a copy\'s `url` (unless it is another record\'s id) to act on it alone. A record for the id that this server could not use as the event is named in `unreadableCopies` beside the event it could use, and the write tools refuse the id while one is there; `misdirected: true` marks some, not all, of those at an address not asked for or not inside that calendar. With no usable event the call fails naming them. ' +
          'A collection broken in the calendar listing was not searched: a trailing "Note:" line containing "' + BROKEN_COLLECTION_PHRASE + '" gives its path, and a "Calendar event not found" error carries it too, since the event may be there. An answer that cannot be parsed fails the call, never reads as not found.',
        inputSchema: {
          type: 'object',
          properties: {
            eventId: {
              type: 'string',
              description: 'ID of the event to read.' + CALENDAR_EVENT_ID_DESC,
            },
            occurrence: {
              // 'null' is admitted because it reads as omitted; a validating client would refuse it first.
              type: ['string', 'null'],
              description: 'Read one occurrence of a repeating event, with its own start, end and content whether or not it has been edited on its own: ' + CALENDAR_OCCURRENCE_DESC + ' Refused on an event that does not repeat, and on a series this server cannot read one occurrence of (one with `recurrenceDates`, among others); the error says why.',
            },
          },
          required: ['eventId'],
        },
      },
      {
        name: 'create_calendar_event',
        description: `Create an event, repeating when \`recurrenceRule\` is given. A date-only start and end make an all-day event, and end is exclusive: a one-day event on 2026-04-01 has end 2026-04-02. An all-day event is created free and a timed one busy, unless \`transparency\` says otherwise. start and end are both dates or both times, end later than start. A time with no Z or offset is a wall clock in \`timeZone\`, or else the configured zone; one with Z or an offset names its own instant. Both are written in that one zone, so an event whose ends sit in different zones cannot be made here. A wall clock the zone skips when daylight saving starts is moved forward by the gap (02:30 is written as 03:30), unless the event repeats (see \`recurrenceRule\`); one it repeats is read as its first pass. A Z/offset value in the second pass of a repeated hour has no clock there: with both values Z/offset, both are written in UTC; beside a wall clock it is refused. Spellings are as \`start\` gives them. The response gives the stored start and end on the configured clock, each with where it was written: a zone (and its clock there, where not the configured one), UTC, floating, or all-day. ` +
          `An error after which the event may be stored says so and gives the event ID to look for, since another try would make a second event; with participants and notify on, it says they may already have been mailed. Participants are emailed an invitation unless notify: false (see \`notify\`). With no \`reminders\`, the event follows its calendar's default reminders (see \`reminders\`). Text over ${MAX_ICAL_FIELD_KB}KB in a field, more than ${MAX_ICAL_PARTICIPANTS} participants, or over ${MAX_ICAL_TOTAL_KB}KB of text in all is refused, never truncated. ` +
          'A collection broken in the calendar listing cannot be the target: naming it is refused as "Calendar not found", listing the calendars that answered and its path. A write elsewhere succeeds with a trailing "Note:" line containing "' + BROKEN_COLLECTION_PHRASE + '" naming it.',
        inputSchema: {
          type: 'object',
          properties: {
            calendarId: {
              type: 'string',
              description: `Which calendar to create the event in (required). ${CALENDAR_ID_MATCHING_DESC}`,
            },
            title: {
              type: 'string',
              description: `Event title (max ${MAX_ICAL_FIELD_KB}KB); trimmed, and a blank one is refused.`,
            },
            description: {
              type: 'string',
              description: `Event description (optional, max ${MAX_ICAL_FIELD_KB}KB); trimmed, and a blank one is refused.`,
            },
            start: {
              type: 'string',
              description: 'Start: a date for an all-day event, or a time, read as the description says. Only these spellings: 2026-04-07, 2026-04-07T14:00:00, 2026-04-07T14:00:00Z or 2026-04-07T14:00:00+10:00 (or +1000); anything else, such as 2026/04/07 or "April 7 2026", is refused. The day must exist in its month, hours run 00-23 (for 24:00:00 pass 00:00:00 the next day), and the year must stay within 0001-9999 on the clock it is written in.',
            },
            end: {
              type: 'string',
              description: 'End, exclusive: the same spellings as start, a date exactly when start is one, and later than start.',
            },
            location: {
              type: 'string',
              description: `Event location (optional, max ${MAX_ICAL_FIELD_KB}KB); trimmed, and a blank one is refused.`,
            },
            transparency: {
              type: 'string',
              enum: [...TRANSPARENCY_VALUES],
              description: 'Whether the event blocks free/busy: "busy" or "free". Omit for the default the description gives.',
            },
            timeZone: {
              // 'null' stays a valid schema type: it is a real input with its own tailored
              // rejection, which a validating client would otherwise pre-empt with a generic
              // schema-mismatch error.
              type: ['string', 'null'],
              description: `IANA zone name (e.g. "Australia/Sydney") that a start/end with no Z, offset or date-only form is read in, and the event written in. Omitted, the account's configured zone (${CONFIGURED_TIMEZONE}) is used. "floating" writes the times with no zone, so they are that clock time wherever they are read. A zone name must contain a region slash or be "UTC", so an abbreviation such as "EST" is refused, and so is a name this server cannot resolve, such as a Windows zone name a read can return. An Etc/GMT name carries the POSIX sign, the inverse of its offset: "Etc/GMT+10" is UTC-10:00. The zone is written in its canonical IANA spelling ("us/pacific" as "America/Los_Angeles"). Refused beside a value with Z, an offset or a date only, and as null or blank. An event spanning more than a century, starting before 3 January of year 2 or ending in year 10000 or later (UTC) cannot carry a time zone definition and is refused, the error stating the bound.`,
            },
            participants: participantsSchemaProperty(
              `Event participants (optional, at most ${MAX_ICAL_PARTICIPANTS}); this account is added as organizer, and, when they are invited, as an accepted participant. Your own addresses are not written as guests, and an address listed twice is written once.`,
              '',
            ),
            notify: {
              type: ['boolean', 'string'],
              description: lenientBool('Whether the participants are emailed an invitation. Default true: the server invites them as soon as the event is written. false writes each attendee silent (get_calendar_event shows `silent: true`), so the server mails them nothing now and nothing on any later update or delete, until update_calendar_event with notify: true invites them. Ignored without participants. The response says which was asked of the server; it cannot say whether mail went'),
            },
            reminders: remindersSchemaProperty('Omitted, the event follows its calendar\'s default reminders, if the calendar has any, as an event made in Fastmail does; [] makes an event with none.'),
            recurrenceRule: recurrenceRuleSchemaProperty(
              'Makes the event repeat',
              'Once made, update_calendar_event can change one occurrence, one and every later one, or the whole series, and delete_calendar_event can delete the same, but for some single occurrences.',
            ),
          },
          required: ['calendarId', 'title', 'start', 'end'],
        },
      },
      {
        name: 'update_calendar_event',
        description: `Update an event, or part or all of a repeating one. ${CALENDAR_SCOPE_DESC} \`recurrenceRule\` on an event that does not repeat makes it repeat. A field left out is unchanged, and everything else stored is kept. An event someone else organises is refused (answer it with respond_to_calendar_event), except that its \`transparency\` and \`reminders\` can be changed, in a call that passes nothing else but the part of a repeating one; that write mails no one. Adding guests to an event that has none besides you invites them and lists you as an accepted participant unless notify is false; on an event with no organizer it also makes you its organizer. A blank title, description or location is refused; clearFields deletes description, location or transparency. ` +
          `A new time is written in the event's own zone: a wall clock (no Z or offset) is read in \`timeZone\`, or else the configured zone, a Z/offset value names its own instant, and either is written as that instant on the clock of the zone that side is stored in, so "06:00" passed on an Australia/Sydney account for an event stored in Pacific/Auckland is written as 08:00 there. On a floating event a wall clock stays floating, and a Z/offset value is written in the configured zone, or refused if the event repeats. A value for a side stored in UTC stays in UTC with \`series\` or \`fromOccurrence\`, and is otherwise written in the configured zone, or in the named zone the other side keeps, and on an event that does not repeat a UTC side left alone is rewritten to the same instant on that clock (both stay in UTC where that instant is a second pass through a repeated hour). A wall clock the zone skips when daylight saving starts is moved forward, unless the event repeats; one it repeats is read as its first pass; a Z/offset value in the second pass is written in UTC only when both values end up in UTC, and is refused otherwise. Spellings are as \`start\` gives them. ` +
          `A new value must end up in the same form as the start or end it sits beside, passed or stored, with end later than start, so moving an event to another day takes both start and end; ends in two different named zones are ordered by instant, or not at all where either cannot be resolved. An event stored with a length instead of an end keeps it when only start changes, so its end moves too; passing end replaces it. A repeating event, or one made to repeat, always works that way, end alone setting the length; where it ends in another zone than it starts in, or start changes between a date and a time (except with \`series\` or \`fromOccurrence\`), pass both. A stored start or end that is malformed, or in a zone this server cannot resolve, refuses a write into it. Free/busy changes only through \`transparency\` or clearFields, and reminders through \`reminders\`, or where a series switches between all-day and timed. The response gives each side written on the configured clock and where it was written: a zone (and its clock there, where not the configured one), UTC, floating or all-day. ` +
          `Mail follows \`notify\`. A changed or rewritten start resets guests' answers to not answered even with no mail, with \`series\` on each edited occurrence too, but not with \`fromOccurrence\`; the response says how many. Warning: \`participants\` replaces the guest list; a guest who stays keeps everything stored of them (silent or not, their answer unless reset), but for a new name you pass (an empty one removes theirs); your own lines (as organizer, and any alias's) are kept, and participants: [] removes every guest. Text over ${MAX_ICAL_FIELD_KB}KB in a field, more than ${MAX_ICAL_PARTICIPANTS} participants, or over ${MAX_ICAL_TOTAL_KB}KB in all is refused, never cut. ` +
          'A collection broken in the calendar listing was not searched: a copy of the event there is not patched, and a trailing "Note:" line containing "' + BROKEN_COLLECTION_PHRASE + '" names its path; a "Calendar event not found" error carries it too.',
        inputSchema: {
          type: 'object',
          properties: {
            eventId: {
              type: 'string',
              description: 'ID of the event to update.' + CALENDAR_EVENT_ID_DESC + CALENDAR_WRITE_ID_DESC +
                ' On an event that does not repeat and lists any attendee, you included, a new start, end, location or participants is refused where the stored revision number cannot be raised; the error says what can still be changed.',
            },
            occurrence: {
              // 'null' is admitted because it reads as omitted; a validating client would refuse it first.
              type: ['string', 'null'],
              description: 'Change one occurrence of the repeating event eventId names and leave the others as they are: ' + CALENDAR_OCCURRENCE_DESC + CALENDAR_NO_CHANGE_DESC +
                ' Every field applies to that occurrence alone, `start` and `end` being its own new times and `participants` its own guest list. A new start daylight saving skips is kept as given and falls later, as `recurrenceRule` says. A new end it skips, or a start in the second pass of an hour daylight saving repeats, is refused, never moved. A start another occurrence already has is taken, both stay listed, and the response says so; it is refused where the repeat rule is not one create_calendar_event could make. On a floating series new times are plain clocks, and Z, an offset or `timeZone` is refused. ' +
                'On an invitation someone else organises, only `transparency` and `reminders` can change. Some series are refused; the error says why. ' +
                'The calendar server is asked before the write whether the occurrence exists, and after it whether that occurrence, and no other within 14 hours of where it was or went, reads as changed, reminders included. If not, the write is undone and the call fails, unless it was sent with mail on (see `notify`), when it is left as it is. A result can start "Not confirmed" (that check could not be made, or the write gave an error and may not be stored) or "Not as asked" (the write was stored wrongly and was not undone, or not shown to be). Once the write is sent, an error, or a result that starts "Not confirmed" or "Not as asked", carries the record from before it, raw, as `previousICalendar`.',
            },
            fromOccurrence: {
              type: ['string', 'null'],
              description: 'Change one occurrence, not the first, and every later one, as the Fastmail web app\'s "This and all future occurrences" does: they become a series of their own with a new event id, and the original series ends before them. ' +
                'Pass that occurrence\'s `recurrenceId` from list_calendar_events, spelled as `occurrence` is. The change is made to the series from there on, as with `series: true`: `start` and `end` are the times the series is to have at that occurrence, on another date too, with no moveSeriesTo, and the later ones follow. ' +
                'So where that occurrence, or a later one, was edited on its own, each value of its own stays (but for its reminders and free/busy where the series switches between all-day and timed) and it goes along as an edited one; the response names what the one passed here keeps, and a start or length a new zone or all-day form gives it that is neither its own nor the series\', and `occurrence` changes it. Where the series has every value passed already, nothing is written and the response says so, whatever an edited occurrence has. ' +
                'A `start` early enough puts the new series on dates the original still has. The response names each date both then have an occurrence on. ' +
                'Later deleted and edited occurrences go to the new series; which are later goes by the occurrence each stands for, so an earlier one moved past this date stays with the original. With no `recurrenceRule` the new series keeps the rule, with the occurrences left of a count, or the same `until`; the stored rule passed back means the same, and a new one counts from the new series\' start. ' +
                'Refused: the first occurrence, or one with none left before it (use `series`), the last (use `occurrence`), recurrenceRule in clearFields, a series someone else organises, and one whose rule create_calendar_event could not make, among others; the error says why. ' +
                'The response gives the new event id, where the original now ends and what went along. The new series is stored first, and the original is ended only once that one reads back as sent. Where the original then cannot be ended, the new series is removed again, unless it was sent with mail on: both are then left stored. An error that starts "Nothing was changed" means that. A result that starts "Not confirmed" or "Not as asked" says what is known of the two records, how to find out the rest, that occurrences are listed twice while both are in full, and how to finish or go back, and carries the record from before, raw, as `previousICalendar` once the new one was sent. ' +
                'To undo a finished one, delete the new series and give the original its old recurrenceRule with `series: true`; its later deleted and edited occurrences are not restored by that.',
            },
            series: {
              type: ['boolean', 'string'],
              description: lenientBool('true changes every occurrence of the repeating event eventId names. A changed field also changes on an occurrence edited on its own whose value was the series\' old one; one with a value of its own keeps it.' + CALENDAR_NO_CHANGE_DESC + ' ' +
                '`start` and `end` are the first occurrence\'s own new times (get_calendar_event shows them), not a later row\'s. Where that start is stored at a time daylight saving skips, the later time shown for it passed back is no change, and the others stay at the stored time. When `start` moves, deleted occurrences stay deleted at the new time, an edited occurrence whose clock time, in whatever zone it is stored, is not the series\' keeps its start (except one whose start, in whatever zone, and `recurrenceId` are both stored at the later time a skipped hour falls at, which moves with the series), and an `until` in the rule becomes the end of its day, which can let in one more occurrence that day. `timeZone` beside both puts the series in that zone: every occurrence keeps its clock time there, except one stored in a third zone, whose start stays, and the start is on another date only where its clock is. `timeZone` "floating" takes every occurrence off the series\' zone, but one stored in any other form than the series\' stays as it is. ' +
                'A `start` that is a date makes a timed series all-day, and one with a time makes an all-day series timed, in `timeZone` or else the configured zone. Every occurrence then gets the length passed, or with no `end` one day or one hour; free/busy as passed, or free when all-day and busy when timed; and the calendar\'s default reminders for that kind of event in place of its own, or the `reminders` passed. An occurrence edited to a time or length of its own keeps it: in a series made all-day it reads as all-day but any default reminders it gets are those for timed events, and in one made timed an occurrence moved to another date starts at midnight there. ' +
                'Refused: another date than the first occurrence\'s without moveSeriesTo, another named time zone for a series stored in UTC or with an all-day occurrence among timed ones, making all-day, or timed other than on floating time, a series that has an occurrence of that kind already, and a series that lists extra dates, among others; the error says why. ' +
                'The response states a new length or time zone of the series and a moved `until`, each before and after, edited occurrences a new zone puts at another time, the ones a new zone leaves where they were, how many edited occurrences keep a length of their own, and how many starts then have more than one occurrence. The event is read back after the write: a result that starts "Not confirmed" could not be shown to have been stored or not, and it, like an error raised once the write was sent, carries the record from before, raw, as `previousICalendar`'),
            },
            moveSeriesTo: {
              type: ['boolean', 'string'],
              description: lenientBool('Beside series: true, lets `start` put the first occurrence on another date, which moves every occurrence by that many days, except one edited to a time of its own. The rule follows as in the Fastmail web app: weekdays it names are changed for, or joined by, the new start\'s, a "2nd tuesday" becomes the new date\'s own, and `until` keeps its day, even where that is before the new start. The response states the rule before and after, deleted occurrences that come back, and how many occurrences the unmoved `until` leaves where that is fewer or more. A rule this server cannot step needs a new recurrenceRule in the same call. Refused without `series` and `start`'),
            },
            recurrenceRule: recurrenceRuleSchemaProperty(
              'With series: true or fromOccurrence, the new repeat rule of the series or of that part of it; without either, makes an event that does not repeat into a repeating one',
              'A new rule replaces the whole old one, so pass every part of it. Deleted occurrences, and ones edited on their own, stay as stored: an edited one on a date the new rule leaves out still shows. An event stored in UTC is made to repeat only with a new start or end. To stop an event repeating, name recurrenceRule in clearFields.',
            ),
            title: {
              type: 'string',
              description: `New event title (max ${MAX_ICAL_FIELD_KB}KB)`,
            },
            description: {
              type: 'string',
              description: `New event description (max ${MAX_ICAL_FIELD_KB}KB)`,
            },
            start: {
              type: 'string',
              description: 'New start: a date for an all-day event, or a time, read and written as the description says. Only these spellings: 2026-04-07, 2026-04-07T14:00:00, 2026-04-07T14:00:00Z or 2026-04-07T14:00:00+10:00 (or +1000); anything else, such as 2026/04/07 or "April 7 2026", is refused. The day must exist in its month, hours run 00-23 (for 24:00:00 pass 00:00:00 the next day), and the year must stay within 0001-9999 on the clock it is written in.',
            },
            end: {
              type: 'string',
              description: 'New end, exclusive: the same spellings as start, in the same form as the start it sits beside and later than it.',
            },
            location: {
              type: 'string',
              description: `New event location (max ${MAX_ICAL_FIELD_KB}KB)`,
            },
            transparency: {
              type: 'string',
              enum: [...TRANSPARENCY_VALUES],
              description: 'Whether the event blocks free/busy: "busy" or "free". Sets or replaces the stored value; omit to leave it. Not with transparency in clearFields.',
            },
            timeZone: {
              // 'null' stays a valid schema type, as on create_calendar_event.
              type: ['string', 'null'],
              description: 'IANA zone name (e.g. "Australia/Sydney") for a start/end with no Z, offset or date-only form passed in this call. With both start and end it re-zones the event, or the whole series or part `series` or `fromOccurrence` names: both are read and written in it. It is refused for one occurrence of a floating series, unless that one has a zone of its own. With one, it only says how to read that value, which is still written in the event\'s own zone (on a floating event, as the configured clock of that instant). To re-zone, pass both as that zone\'s clock times: a read shows the configured clock, so resending those unchanged moves the event. Refused alone, beside a value with Z, an offset or a date only, and as null or blank. "floating" in place of a name takes the time zone off the event, or the part of a repeating one the call names: pass both start and end, the clock times to store, or neither, to keep the ones it has. For an event or series kept in another named zone, and a series or occurrence kept in UTC, those are on that zone\'s clock, not the clock a read shows, so pass neither unless it is to move; the response gives the start it had where that changed. On an event with no time zone it changes nothing. The name must contain a region slash or be "UTC", so an abbreviation such as "EST" is refused, and so is a name this server cannot resolve, such as a Windows zone name a read can return. An Etc/GMT name carries the POSIX sign, the inverse of its offset: "Etc/GMT+10" is UTC-10:00. The zone is written in its canonical IANA spelling ("us/pacific" as "America/Los_Angeles"). An event spanning more than a century, starting before 3 January of year 2 or ending in year 10000 or later (UTC) cannot carry a time zone definition and is refused, the error stating the bound.',
            },
            participants: participantsSchemaProperty(
              `The new attendee list (at most ${MAX_ICAL_PARTICIPANTS}), replacing the stored one as the description says; omit it to keep the stored list. Your own addresses are not written as guests, so a list of only your own addresses removes every guest, and an address listed twice is written once. Refused on an event holding a guest line this server cannot read. On a repeating event, with \`series\` the list also reaches each occurrence edited on its own whose list was the series', and with \`fromOccurrence\` it is the new series'.`,
              'An attendee who stays keeps whether they are silent; a new one is written silent when notify is off for this call and ordinary when it is on, and notify: true makes every attendee ordinary. A removed attendee who was not silent is sent a cancellation only when notify is on. Omitting participants does not stop mail on an update; notify does.',
            ),
            notify: {
              type: ['boolean', 'string'],
              description: lenientBool('Whether the server\'s scheduling mail runs for this change: invitations, updates and cancellations to the attendees of an event you organise. Omitted, it is on when this change adds guests to an event that has none besides you, and otherwise only when the event has not ended (judged on the end this change leaves) and at least one attendee is mailed, that is, not shown `silent: true` by get_calendar_event. When this change adds no guests, it is off for an event with no organizer. Even on, the server may send nothing for an event that ended long ago. false suppresses this one write\'s mail and marks nothing on the event. true on an event you organise also clears the silent mark from every attendee, which invites them; passed alone, that is an update in itself (not with `fromOccurrence`), and notify alone is otherwise refused as changing nothing. On a repeating event it goes by the guests of the part named and by when that part ends: with `occurrence` that occurrence, otherwise the last occurrence; a series with no end has not ended, nor has one with an occurrence to come before this change that this change leaves without. With `occurrence` or `series`, a change to nothing but `reminders` or `transparency` mails no one, even with true. With `fromOccurrence` both series are mailed to their guests, whatever changes. With mail on, nothing is undone when a write goes wrong, since that would mail them again. A result or error after which the change may be stored, on any event, says that the guests may already have been mailed, and another try can mail them again. The response says what was asked of the server and why; it cannot say whether mail went'),
            },
            reminders: remindersSchemaProperty(
              'The whole list: a stored reminder left out is removed, which is refused unless replaceReminders is true, the refusal listing what would go. ' +
              'Pass get_calendar_event\'s `reminders` back with your change (`default` is ignored; an entry shown `unsupported` goes back exactly as shown): a reminder that stays keeps everything stored on it, and a call that only adds needs no flag. Changing a reminder\'s time or action is removing it and adding another, so it needs the flag. ' +
              'One shown `unsupported` is never removed here and need not be passed. Omitted, the reminders are untouched; [] removes every one this server can write. A call that also changes the event between all-day and timed is refused: make that change first. With `series` or `fromOccurrence` it is taken, unless it also clears recurrenceRule: the list, in the new kind\'s form, then replaces every occurrence\'s reminders without the flag, `unsupported` ones included, and omitted, every occurrence goes on the calendar\'s defaults. ' +
              'Any change to an event that follows its calendar\'s defaults ends that: its reminders become the ones stored on it, the response says so, and nothing else here puts it back. On a repeating event it ends for what the change reaches: one occurrence alone, or with `series` or `fromOccurrence` those occurrences and each edited one that had the series\' reminders, or, on an invitation, none.',
            ),
            replaceReminders: {
              type: ['boolean', 'string'],
              description: lenientBool('Lets `reminders` remove stored reminders; the response then returns each removed one as it was stored. Refused without `reminders`'),
            },
            clearFields: {
              type: ['array', 'string'],
              items: { type: 'string', enum: ['description', 'location', 'transparency', 'recurrenceRule'] },
              description: 'Properties to delete: description, location, transparency, recurrenceRule; a field named here is not also passed as a value. recurrenceRule, only with series: true, stops the event repeating: one event is left, at the first occurrence\'s start, every other occurrence is gone, and the response returns the stored record from before, raw, as `previousICalendar`. Where the first occurrence had been deleted or edited on its own, the event left is that occurrence as the series first had it, and the response says so. The call\'s other changes apply to that event as to one that does not repeat, so its date, its time zone, and all-day or timed can change with it. Clearing transparency deletes the stored free/busy statement and leaves the event busy; on a repeating event already busy it changes nothing.' + LENIENT_LIST_DESC,
            },
          },
          required: ['eventId'],
        },
      },
      {
        name: 'delete_calendar_event',
        description:
          'Delete a calendar event by id, or part or all of a repeating one. ' + CALENDAR_SCOPE_DESC +
          ' Deleting is irreversible: nothing goes to Trash, and for a single event only its id and url are echoed back. A wrong id that names a real single event still deletes it, so call get_calendar_event first if the id might be wrong; that response is the only copy you will have, and it shows who will be mailed.' +
          ' Can send mail, as `notify` says: deleting an event you organise asks the server to email its attendees a cancellation from this account, and deleting an invitation you received asks it to email the organizer a decline, with no send_draft call; pass notify: false to drop one quietly. Where a single event\'s delete can mail someone, an error after which it may be gone says so, and who may already have been mailed, and carries the stored record, raw, as `previousICalendar`.' +
          ' With `series: true`, every occurrence goes, past and future. A series that lists extra dates is refused, except an invitation whose rule gives those dates anyway. The response echoes the stored record, raw, as `previousICalendar`, and says when create_calendar_event cannot make a series with those times and that rule again; one it can make comes back without its deleted and edited occurrences and anything it has no parameter for. The server is asked afterwards whether the event is gone: a first line saying "Not confirmed" means that could not be told, and an error raised once the delete was sent carries `previousICalendar` too.' +
          ' With `occurrence`, that occurrence goes, edited on its own or not, and every other survives. The series keeps its rule and gains an exclusion at the start it gave that occurrence. The series is read again afterwards: where that does not show this occurrence alone gone, the earlier record is put back and the call fails. If it was sent with mail on, and so is not put back, or that could not be shown, or the reading could not be made, the call still returns, its first line saying "Not removed" (the server still lists it, and the exclusion may have removed a different one) or "Not confirmed" (what became of it is unknown). The response, or an error raised once the delete was sent, echoes the stored record before the write, raw, as `previousICalendar`, the only place what an edited occurrence had of its own is kept: create_calendar_event can remake the occurrence from it as a single event outside the series, without anything it has no parameter for, but no tool removes an exclusion, so the occurrence cannot be put back into the series.' +
          ' Of an invitation someone else organises, `occurrence` declines that occurrence instead, as the Fastmail web app does: it is stored as declined with no reminder, nothing is excluded, your answer to the series stays, list_calendar_events goes on listing it, and the organizer may be mailed; "Not declined" or "Not as asked" then takes the place of "Not removed". ' +
          'With `fromOccurrence`, that occurrence and every later one go, edited ones included, and the series ends before them. The response says where the series now ends and how many edited and deleted occurrences were dropped, and echoes the stored record from before, raw, as `previousICalendar`: update_calendar_event with `series: true` and the old recurrenceRule brings the later occurrences back, without those edits, and with the deleted ones listed again. "Not confirmed" and an error mean what they do with `series`.' +
          ' A collection broken in the calendar listing was not searched: a copy with the same id there survives, and a trailing "Note:" line containing "' + BROKEN_COLLECTION_PHRASE + '" names its path; a "Calendar event not found" error carries it too.',
        inputSchema: {
          type: 'object',
          properties: {
            eventId: {
              type: 'string',
              description: 'ID of the event to delete.' + CALENDAR_EVENT_ID_DESC + CALENDAR_WRITE_ID_DESC,
            },
            notify: {
              type: ['boolean', 'string'],
              description: lenientBool('Whether the server\'s scheduling mail runs for this delete: a cancellation to the attendees of an event you organise, or a decline to the organizer of an invitation you received. Omitted, it is on only when the event has not ended and, for an event you organise, at least one attendee is mailed, that is, not shown `silent: true` by get_calendar_event; for an invitation you received it is on until the event ends, unless it leaves mail to another client. Of a repeating invitation, with `occurrence` it is on until that occurrence ends, and with `series` it is on only if you have answered the series (or, where it does not list you, an occurrence that does and is neither ended nor cancelled) and its last occurrence has not ended, as far as can be told; it is off for what the organizer has cancelled. It is off for an event with no organizer, whose attendees were never mailed. Even on, the server may send nothing for an event that ended long ago. false suppresses both the cancellation and the decline. Of a repeating event you organise, with `occurrence` it goes by whether that occurrence has ended, otherwise by whether the last one has. Its guests are sent a cancellation with `series`, and otherwise the series without what was deleted; with mail on nothing is undone when that goes wrong, since it would mail them again. The response says what was asked of the server and why; it cannot say whether mail went'),
            },
            series: {
              type: ['boolean', 'string'],
              description: lenientBool('true deletes every occurrence of the repeating event eventId names. Refused on an event that does not repeat, and beside `occurrence` or `fromOccurrence`'),
            },
            occurrence: {
              // 'null' is admitted because it reads as omitted; a validating client would refuse it first.
              type: ['string', 'null'],
              description: 'Delete one occurrence of the repeating event eventId names: ' + CALENDAR_OCCURRENCE_DESC + ' It never falls back to deleting the whole event. Refused, with nothing deleted: the only occurrence left (use `series`), one with no other found within about 8 years of it (8 times the interval on a yearly rule), one not at the series\' own time of day, and a series with `recurrenceDates` its rule does not give anyway, among others; the error says why.',
            },
            fromOccurrence: {
              type: ['string', 'null'],
              description: 'Delete one occurrence of the repeating event eventId names and every later one: pass that occurrence\'s `recurrenceId`, spelled as `occurrence` is. Edited and floating ones are taken. Which are later goes by the occurrence each edited one stands for, so an earlier one moved past this date stays. Refused, with nothing deleted: the first occurrence, or one with none left before it (use `series`), the last (use `occurrence`, unless the error names another way), a series someone else organises, and one whose repeat rule create_calendar_event could not make, among others; the error says why. null reads as omitted.',
            },
          },
          required: ['eventId'],
        },
      },
      {
        name: 'respond_to_calendar_event',
        description:
          'Answer an invitation in this account\'s calendar: accepted, declined or tentative.' +
          ' Sends mail: Fastmail\'s calendar server emails the organizer your reply as soon as it is written, one email for each of your addresses it answers, with no send_draft call.' +
          ' A repeating invitation is answered one part at a time: `occurrence` for one occurrence, or `series: true` for all; neither or both is refused, and so is either on an event that does not repeat. An answer to one occurrence leaves your answer to the series as it is. An answer to all does not change an occurrence you had given another answer by itself, and `keptAnswers` counts those.' +
          ' Only your own attendee status changes, with a few marks kept beside an answer to a repeating one; everything else stays as stored. Each of this account\'s calendar addresses the invitation lists is answered. Answering with the status you already have writes and sends nothing and returns `unchanged: true`; otherwise `answered` lists the addresses answered.' +
          ' Refused, with nothing written: an event or occurrence that has ended, an event that cannot be placed in time, your own event, one with no organizer, one not listing you, a cancelled one, and one whose organizer or your line leaves scheduling to another client.' +
          ' An answer to a repeating event is read back: `unconfirmed` in place of `answered` means it was not shown to be stored as asked, and holds what is known in `failure` and the stored record from before, raw, in `previousICalendar`, as an error raised once it was sent also does. Nothing is written back then, and the organizer may already have been mailed.' +
          ' A collection broken in the calendar listing was not searched: the copy found is answered, with a trailing "Note:" line containing "' + BROKEN_COLLECTION_PHRASE + '" naming its path; a "Calendar event not found" error carries it too.',
        inputSchema: {
          type: 'object',
          properties: {
            eventId: {
              type: 'string',
              description: 'ID of the event to answer.' + CALENDAR_EVENT_ID_DESC + CALENDAR_WRITE_ID_DESC,
            },
            response: {
              type: 'string',
              enum: ['accepted', 'declined', 'tentative'],
              description: 'Your answer. Read in any case.',
            },
            occurrence: {
              // 'null' is admitted because it reads as omitted; a validating client would refuse it first.
              type: ['string', 'null'],
              description: 'Answer one occurrence of the repeating invitation eventId names: ' + CALENDAR_OCCURRENCE_DESC,
            },
            series: {
              type: ['boolean', 'string'],
              description: lenientBool('true answers every occurrence of the repeating invitation eventId names'),
            },
          },
          required: ['eventId', 'response'],
        },
      },
      {
        name: 'list_task_lists',
        description:
          'List the task lists in this account, each with its `name` and `url`; either is a `listId`. The Fastmail web app has no screen for tasks, so these tools and other CalDAV apps are where they show. ' +
          'The server is asked on every call, so a list another app has just made is there. With none, the answer is empty and a "Note:" line names create_task_list. ' + TASK_BROKEN_DESC,
        inputSchema: {
          type: 'object',
          properties: {},
        },
      },
      {
        name: 'create_task_list',
        description:
          'Make a task list, and return its `name` and `url` as the server then shows them. It cannot be renamed or removed by these tools once made, so check the name first. ' +
          'Refused: a name that a calendar or a task list already has, compared case-sensitively, and one the server would read back differently, such as "1.0" as "1". An error after which the list may have been made says so and names list_task_lists: look there before trying again. ' + TASK_BROKEN_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            name: {
              type: 'string',
              description: `Name of the list (max ${MAX_ICAL_FIELD_KB}KB); trimmed. Refused when blank, or holding a tab, a line break or another control or invisible formatting character.`,
            },
          },
          required: ['name'],
        },
      },
      {
        name: 'list_tasks',
        description:
          'List tasks from one task list or from all of them, soonest due first and those with no due date last. Completed tasks are hidden by default: see `status`. ' +
          'A row has the task\'s `id`, `url`, `list` (the list\'s name), `title`, `notes`, `due`, `timeZone`, `recurrenceRule` and `status`, with what is empty left out, and `completedAt` once completed. ' + TASK_TIMES_DESC +
          'A repeating task is one row, at the date it is now due; ticking it moves that date on. ' +
          '`outOfShape` marks a task another app stored in a form these tools do not write, saying what is different: complete_task and update_task refuse it, delete_task takes it. It counts as open unless its status is completed. ' +
          'A row with `unreadable` is a record this server cannot read as a task, with its `url`, `list` and why; whether it is done is unknown, and it is listed with the open ones. ' +
          'With no task list at all the answer is empty and a "Note:" line names create_task_list. A list that fails to be read fails the call. ' + TASK_BROKEN_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            listId: {
              type: 'string',
              description: `Which task list to read; leave it out to read every one (an empty string is refused, not read as all). ${TASK_LIST_ID_DESC}`,
            },
            status: {
              type: 'string',
              enum: ['open', 'completed', 'all'],
              description: 'Which tasks to show: "open" (the default), "completed" or "all".',
              default: 'open',
            },
            limit: {
              type: ['number', 'string'],
              description: 'Maximum number of tasks to return (default: 50, max: 100); a larger value is reduced to 100.',
              default: 50,
            },
            position: {
              type: ['number', 'string'],
              description: '0-based offset into the whole ordered list. The summary states the total that matched, and a `nextPosition` to pass back here while more remain. Each page reads the lists again, so a task added, moved on or deleted between calls can repeat or skip a row. A whole number, 0 or more.',
            },
          },
        },
      },
      {
        name: 'create_task',
        description:
          'Add a task to a task list: a reminder with a `due`, or a plain item with none. Repeats when `recurrenceRule` is given, which needs a `due`. No alarm is set: whether anything alerts at the due time is up to the app that reads the list. ' +
          'Returns the `id` and `url` the new task was sent with; it is not read back. ' + TASK_TIMES_DESC +
          'An error after which the task may be stored says so and gives the id to look for: look for it with list_tasks before trying again, since another try would make a second one. ' + TASK_BROKEN_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            listId: {
              type: 'string',
              description: `Which task list to add it to. ${TASK_LIST_ID_DESC}`,
            },
            title: {
              type: 'string',
              description: `What the task is (max ${MAX_ICAL_FIELD_KB}KB); trimmed, and a blank one is refused.`,
            },
            due: {
              type: 'string',
              description: taskDueDesc(`the configured zone (${CONFIGURED_TIMEZONE})`),
            },
            notes: {
              type: 'string',
              description: `More about the task (optional, max ${MAX_ICAL_FIELD_KB}KB); trimmed, and a blank one is refused.`,
            },
            timeZone: {
              // 'null' stays a valid schema type, as on create_calendar_event.
              type: ['string', 'null'],
              description: TASK_ZONE_DESC,
            },
            recurrenceRule: taskRuleSchemaProperty('Makes the task repeat from its `due`:'),
          },
          required: ['listId', 'title'],
        },
      },
      {
        name: 'update_task',
        description:
          'Change a task: only the fields passed change, and `clearFields` removes one. Returns the `task` as it was written, not read back. Where it already has every value passed, nothing is written and `unchanged` says so. ' + TASK_TIMES_DESC +
          'On a repeating task a new `due` needs a `recurrenceRule` in the same call, and the task then repeats from the new date by that rule; or list recurrenceRule in clearFields to stop it repeating. To undo a tick that moved one on, pass the old `due`, `timeZone` and `recurrenceRule`. ' +
          'Refused: a task marked `outOfShape` or `unreadable` by list_tasks, and one that has changed since this call read it. An error after which the change may be stored says so: look at the task with list_tasks before trying again. ' + TASK_BROKEN_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            taskId: {
              type: 'string',
              description: TASK_ID_DESC,
            },
            title: {
              type: 'string',
              description: `New title (max ${MAX_ICAL_FIELD_KB}KB); trimmed, and a blank one is refused.`,
            },
            due: {
              type: 'string',
              description: taskDueDesc(`the zone the task has, or the configured one (${CONFIGURED_TIMEZONE}) where it has none`),
            },
            notes: {
              type: 'string',
              description: `New notes (max ${MAX_ICAL_FIELD_KB}KB), replacing the old; trimmed, and a blank one is refused.`,
            },
            timeZone: {
              // 'null' stays a valid schema type, as on create_calendar_event.
              type: ['string', 'null'],
              description: TASK_ZONE_DESC,
            },
            recurrenceRule: taskRuleSchemaProperty('Makes the task repeat, or replaces its whole repeat rule:'),
            clearFields: {
              type: ['array', 'string'],
              items: { type: 'string', enum: ['due', 'notes', 'recurrenceRule'] },
              description: 'Fields to remove: due, notes, recurrenceRule; one named here is not also passed as a value. Clearing recurrenceRule leaves a single task at the date it is now due. Clearing due on a repeating task needs recurrenceRule cleared too.' + LENIENT_LIST_DESC,
            },
          },
          required: ['taskId'],
        },
      },
      {
        name: 'complete_task',
        description:
          'Tick a task, or untick a completed one with `completed: false`. A task that does not repeat is marked completed. ' +
          'A repeating one is not: it moves to its next date that has not passed and stays open, and the date done is not recorded. Ticking it is not repeatable: sent twice, it moves the task on twice, so after an error look at the task with list_tasks before trying again. ' +
          'Returns the `task` as it was written, not read back. When a repeating one moved, `moved` has its `due` before (`from`) and after (`to`), `count` the times left before and after where its rule has a count, and `skipped` says when it really falls if daylight saving skips its clock time that day. `finished` says that a repeating task had no date left, so it is now completed. ' +
          '`unchanged` says that the task already was as asked, so nothing was written. ' + TASK_TIMES_DESC +
          'Refused: a task marked `outOfShape` or `unreadable` by list_tasks, and one that has changed since this call read it. ' + TASK_BROKEN_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            taskId: {
              type: 'string',
              description: TASK_ID_DESC,
            },
            completed: {
              type: ['boolean', 'string'],
              description: lenientBool('true ticks the task; false opens a completed one again, at the date it has'),
              default: true,
            },
          },
          required: ['taskId'],
        },
      },
      {
        name: 'delete_task',
        description:
          'Delete a task, a repeating one with all its dates. Irreversible: nothing goes to Trash. To mark one done, use complete_task instead. ' +
          'Any task can be deleted, also one list_tasks marks `outOfShape` or `unreadable`. ' +
          'Returns `deletedTask`, the task as it was (left out when it could not be read), and `previousICalendar`, the stored record, raw, which is the only copy left. A calendar entry another app stored in the same record is deleted with the task, and `alsoDeleted` then says so. create_task can make the task again from `deletedTask`, under a new id, but not one that was out of shape, nor anything else another app stored on it. An error raised once the delete was sent carries `previousICalendar` too. ' + TASK_TIMES_DESC +
          'A task that has changed since this call read it is refused. ' + TASK_BROKEN_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            taskId: {
              type: 'string',
              description: TASK_ID_DESC,
            },
          },
          required: ['taskId'],
        },
      },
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
      {
        name: 'mark_email_read',
        description: 'Mark one email read or unread (its $seen keyword); nothing else changes, and the rest of its conversation is not touched. Returns a one-line confirmation, or an error if the server does not update it. For several messages use bulk_mark_read.',
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'ID of the email to mark',
            },
            read: {
              type: ['boolean', 'string'],
              description: lenientBool('true to mark as read, false to mark as unread'),
              default: true,
            },
          },
          required: ['emailId'],
        },
      },
      {
        name: 'pin_email',
        description: 'Pin or unpin one email (its $flagged keyword); nothing else changes, and the rest of its conversation is not touched. Returns a one-line confirmation, or an error if the server does not update it. For several messages use bulk_pin.',
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'ID of the email to pin/unpin',
            },
            pinned: {
              type: ['boolean', 'string'],
              description: lenientBool('true to pin, false to unpin'),
              default: true,
            },
          },
          required: ['emailId'],
        },
      },
      {
        name: 'set_email_memo',
        description:
          'Set, replace or clear the Fastmail memo on one message, the private note Fastmail\'s apps show on it: non-blank text sets it, replacing any memo, and blank text clears it.' +
          ' It is written as Fastmail\'s web client writes one: a message in the Memos mailbox linked to this exact copy, with $hasmemo set on the message. A replace writes the new memo before removing the old, and only memos linked to this copy are removed; another copy keeps its own.' +
          ' Refused, with nothing written: a draft (an edit gives it a new Message-ID, cutting the memo loose), a message with no Message-ID, a memo itself, a set with no Memos mailbox, text with no visible characters, any write when the current memo cannot be looked up, and any write whose current memo cannot be echoed exactly (filed in another mailbox too, not one text/plain part, truncated, badly encoded, or its text left out).' +
          ' Returns { memoId } for a set, plus previousMemos, the text of every memo removed, when it replaced one. A clear returns { previousMemos }, { noMemoFound: true } when the message was marked but no memo was found (the mark is removed), or { unchanged: true }. failed says which part of a write did not go through and what was left; possiblyRemovedMemos holds the text of memos whose removal got no usable answer. Nothing is retried.' +
          ' Memo messages still appear in list, search and thread results. A memo the server filed in another thread is not found: a set then leaves two memos, and a clear leaves that one.',
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'ID of the email the memo is on',
            },
            text: {
              type: 'string',
              description: 'The memo as plain text; "" or only whitespace clears it',
            },
          },
          required: ['emailId', 'text'],
        },
      },
      {
        name: 'delete_email',
        description: 'Delete an email by moving it to Trash.' + TRASH_REPLACES_MEMBERSHIP_DESC + ' ' + SEEN_AGGREGATE_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'ID of the email to delete',
            },
          },
          required: ['emailId'],
        },
      },
      {
        name: 'move_email',
        description: 'Move an email to another mailbox. ' + membershipReplaceDesc('add_labels') + ' ' + SEEN_AGGREGATE_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'ID of the email to move',
            },
            targetMailbox: {
              type: 'string',
              description: TARGET_MAILBOX_PARAM_DESC,
            },
          },
          required: ['emailId', 'targetMailbox'],
        },
      },
      {
        name: 'archive_email',
        description:
          'Archive emails the way the Fastmail client does: remove each from the Inbox and keep its other labels, adding the Archive folder (found by role, not name) only when the message would otherwise be filed nowhere. ' +
          'It acts on exactly the ids given: to archive a conversation, pass every message id in it (get_thread lists them). ' +
          'A message already out of the Inbox is left untouched, which counts as success. One out of the Inbox and in Trash, Spam, Drafts, Scheduled, Sent or Snoozed is refused, saying why; one still in the Inbox is archived even if it is also in one of those, though a message also in Scheduled may come back as failed. ' +
          'Returns `{ counts, results }` beside a summary: each distinct id is movedToArchive, removedFromInbox, notInInbox, refused, notFound or failed. ' +
          'Each entry\'s mailboxes/roles are the filing after the write for the two writing outcomes and as read otherwise; read roles for "archive", not the outcome name, to tell whether it is in Archive. Both are absent on notFound and on a failed entry whose filing could not be read; roles is absent when no mailbox it is in has a role, and unresolvedMailboxIds lists ids that could not be named, whose roles are unknown. ' +
          'A per-message problem never throws. An account-wide problem found before writing throws an error saying "Nothing was archived."; if the write itself fails, the outcome is unknown, so re-read the messages. ' +
          SEEN_AGGREGATE_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            emailIds: {
              // Declared array-OR-string so a validating client cannot reject the
              // stringified form before the lenient coercion runs (#98).
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'Message ids (not thread ids) to archive; duplicates are collapsed.' + LENIENT_LIST_DESC,
            },
          },
          required: ['emailIds'],
        },
      },
      {
        name: 'add_labels',
        description: 'Add labels (mailboxes) to an email, keeping the ones it has.' + LABEL_NAMESPACE_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'ID of the email to add labels to',
            },
            mailboxes: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: labelMailboxesDesc('add'),
            },
          },
          required: ['emailId', 'mailboxes'],
        },
      },
      {
        name: 'remove_labels',
        description: 'Remove labels (mailboxes) from an email.' + LABEL_NAMESPACE_DESC + LABEL_REMOVAL_RESCUE_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'ID of the email to remove labels from',
            },
            mailboxes: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: labelMailboxesDesc('remove'),
            },
          },
          required: ['emailId', 'mailboxes'],
        },
      },
      {
        name: 'get_email_attachments',
        description: 'List an email\'s parts as raw JMAP part objects (partId, blobId, type, size, name, disposition, cid), not the simplified shape. An unknown emailId is refused, not answered with an empty list. ' + UNION_SCOPE_DESC + ' A body-embedded part usually has disposition:null, and nothing here tells it from an attached file: the isInline flag is only on get_email (and get_thread with includeBodies), so check there before acting on an entry, e.g. before passing its blobId to edit_draft removeAttachments, which would strip an image the body still shows. ' + MINTED_CID_NONDURABILITY + ' An entry\'s partId or blobId is the durable attachmentId, for download_attachment and for an attachments item (emailId + attachmentId, which needs FASTMAIL_ALLOW_BLOB_ATTACH). download_attachment\'s entry numbers count from this listing, the first entry being "0"; they shift whenever the listing does, and attaching a part to outgoing mail refuses one.',
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'ID of the email',
            },
            raw: {
              type: ['boolean', 'string'],
              description: lenientBool('Return the JMAP attachments array alone. The entries are raw either way, so raw changes only which parts are listed: it drops the body-embedded ones. How many were withheld comes as a separate second message. download_attachment entry numbers always count from the full listing, never from this one.'),
            },
          },
          required: ['emailId'],
        },
      },
      {
        name: 'download_attachment',
        description: 'Download an email attachment. With path, saves it to disk and returns the path and size; a file already there is overwritten without asking, and the result says it replaced an existing file. Without path, returns a download URL, which must be fetched with the account\'s API token in an "Authorization: Bearer" header.',
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'ID of the email',
            },
            attachmentId: {
              type: 'string',
              description: 'Which part to use. ' + ATTACHMENT_REF_DESC,
            },
            path: {
              type: 'string',
              description: `Destination file path to write the attachment to, never a file to read. Absolute or relative; a relative path resolves against ${getDownloadDir() || '~/Downloads/fastmail-mcp/'} (FASTMAIL_DOWNLOAD_DIR), so a bare filename lands there. A path outside that directory, by traversal or symlink, is refused; to save elsewhere, set FASTMAIL_DOWNLOAD_DIR to that root. Parent directories are created.`,
            },
          },
          required: ['emailId', 'attachmentId'],
        },
      },
      {
        name: 'get_thread',
        description: 'Get every email in a conversation thread: metadata and preview, no bodies, unless includeBodies=true, which returns each message\'s text body in the same call. Use that (ideally with stripQuoted) to read a whole conversation rather than one get_email per message. raw=true returns the JMAP objects. ' + MEMO_FIELD_DESC + ' date is local time with a UTC offset (e.g. 2026-03-02T08:00:00+10:00); raw=true gives JMAP\'s UTC. ' + SENT_AT_DESC + ' ' + LOCATION_FIELDS_DESC + ' ' + PREVIEW_SIZE_DESC + ' Drafts are excluded by default; a note says how many are hidden, so you can tell a draft reply exists, except under raw=true, where they are hidden silently. A draft only in Trash is neither shown nor counted. includeDrafts=true includes them. ' + COMPACT_ATTACHMENT_DESC + ' Under includeBodies each message also carries its attachment entries. ' + UNION_SCOPE_DESC + ' ' + INLINE_PAIR_DESC + ' ' + FIELDS_TOOL_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            threadId: {
              type: 'string',
              description: 'ID of the thread/conversation',
            },
            includeDrafts: {
              type: ['boolean', 'string'],
              description: lenientBool('Include draft messages (default false).'),
            },
            includeBodies: {
              type: ['boolean', 'string'],
              description: lenientBool('Return each message\'s bodyText with its metadata, in one call. HTML is not returned (raw=true carries an HTML-only message\'s HTML). A message with no non-empty plain-text part comes back as its HTML converted to text, flagged bodyTextFromHtml:true with bodyHtmlSize; when there is no bodyText, bodyTextUnavailable says why and what to read instead. Drafts are never converted, and hidden drafts are dropped before bodies are read. The bodies together are capped at 100000 bytes: over that the call fails, naming the largest messages, rather than truncating one. Each message\'s attachment entries come too and are not counted in the cap; their sender-supplied names and Content-IDs can be long, so on an attachment-heavy thread project them away with fields (e.g. fields:["id","from","date","bodyText"]).'),
            },
            stripQuoted: {
              type: ['boolean', 'string'],
              description: lenientBool('Requires includeBodies. Removes quoted history from every returned bodyText, leaving each message\'s new text. Quotes stripped from the oldest message may be the only copy of earlier mail. ' + STRIP_QUOTED_DESC),
            },
            fields: fieldsSchemaProperty(' bodyText is filled only under includeBodies, and bodyHtml never; without includeBodies, a projected bodyTextSize brings bodyHtmlSize along on a message with no plain-text part.' + FIELDS_BODY_SIGNALS_DESC),
            raw: {
              type: ['boolean', 'string'],
              description: lenientBool('Return original JMAP response instead of simplified format'),
            },
          },
          required: ['threadId'],
        },
      },
      {
        name: 'get_mailbox_stats',
        description: 'Get a mailbox\'s id, name, role and its total and unread email and thread counts, or every mailbox\'s when none is named.',
        inputSchema: {
          type: 'object',
          properties: {
            mailbox: {
              type: 'string',
              description: STATS_MAILBOX_PARAM_DESC,
            },
          },
        },
      },
      {
        name: 'get_account_summary',
        description: 'Get an account summary: mailbox and identity counts, and each mailbox\'s totalEmails/unreadEmails. The top-level totalEmails, unreadEmails, totalThreads and unreadThreads add up every mailbox\'s own counts, Trash and Spam included, so a message in several mailboxes counts once per mailbox: they are not distinct message or thread counts.',
        inputSchema: {
          type: 'object',
          properties: {},
        },
      },
      {
        name: 'bulk_mark_read',
        description: 'Mark several emails read or unread in one write (their $seen keyword); nothing else changes, and only the ids given, not their conversations. ' + BULK_PARTIAL_FAILURE_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            emailIds: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'Array of email IDs to mark. Duplicates are collapsed.' + LENIENT_LIST_DESC,
            },
            read: {
              type: ['boolean', 'string'],
              description: lenientBool('true to mark as read, false as unread'),
              default: true,
            },
          },
          required: ['emailIds'],
        },
      },
      {
        name: 'bulk_pin',
        description: 'Pin or unpin several emails in one write (their $flagged keyword); nothing else changes, and only the ids given, not their conversations. ' + BULK_PARTIAL_FAILURE_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            emailIds: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'Array of email IDs to pin/unpin. Duplicates are collapsed.' + LENIENT_LIST_DESC,
            },
            pinned: {
              type: ['boolean', 'string'],
              description: lenientBool('true to pin, false to unpin'),
              default: true,
            },
          },
          required: ['emailIds'],
        },
      },
      {
        name: 'bulk_move',
        description: 'Move several emails to a mailbox. ' + membershipReplaceDesc('bulk_add_labels') + ' ' + SEEN_AGGREGATE_DESC + ' ' + BULK_PARTIAL_FAILURE_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            emailIds: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'Array of email IDs to move. Duplicates are collapsed.' + LENIENT_LIST_DESC,
            },
            targetMailbox: {
              type: 'string',
              description: TARGET_MAILBOX_PARAM_DESC,
            },
          },
          required: ['emailIds', 'targetMailbox'],
        },
      },
      {
        name: 'bulk_delete',
        description: 'Delete several emails by moving them to Trash.' + TRASH_REPLACES_MEMBERSHIP_DESC + ' ' + SEEN_AGGREGATE_DESC + ' ' + BULK_PARTIAL_FAILURE_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            emailIds: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'Array of email IDs to delete. Duplicates are collapsed.' + LENIENT_LIST_DESC,
            },
          },
          required: ['emailIds'],
        },
      },
      {
        name: 'bulk_add_labels',
        description: 'Add labels (mailboxes) to several emails, keeping the ones they have.' + LABEL_NAMESPACE_DESC + ' ' + BULK_PARTIAL_FAILURE_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            emailIds: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'Array of email IDs to add labels to. Duplicates are collapsed.' + LENIENT_LIST_DESC,
            },
            mailboxes: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: labelMailboxesDesc('add'),
            },
          },
          required: ['emailIds', 'mailboxes'],
        },
      },
      {
        name: 'bulk_remove_labels',
        description: 'Remove labels (mailboxes) from several emails.' + LABEL_NAMESPACE_DESC + LABEL_REMOVAL_RESCUE_DESC + ' The Archive fallback is decided per message, so a batch can archive some and only unlabel others. An unknown email id or a per-message server failure does not stop the batch: the rest is written, and the error names the failures, how many were written, any message filed in Archive, and how many carried none of these labels.',
        inputSchema: {
          type: 'object',
          properties: {
            emailIds: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'Array of email IDs to remove labels from. Duplicates are collapsed.' + LENIENT_LIST_DESC,
            },
            mailboxes: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: labelMailboxesDesc('remove'),
            },
          },
          required: ['emailIds', 'mailboxes'],
        },
      },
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

    switch (name) {
      // Orchestration for the mailbox tools lives in src/mailbox-handler.ts.
      case 'list_mailboxes':
        return { content: await listMailboxes(args, client) };

      case 'create_mailbox':
        return { content: await createMailbox(args, client) };

      case 'delete_mailbox':
        return { content: await deleteMailbox(args, client) };

      case 'list_emails':
        return { content: await listEmailsTool(args, clampLimit((args as any).limit, 20, 100), client) };

      case 'get_email':
        return { content: await getEmailTool(args, client) };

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

      // Calendar operations use CalDAV directly.
      // JMAP Calendars: spec not yet finalized, Fastmail has not enabled JMAP calendar support.
      // Existing JMAP calendar code in contacts-calendar.ts has known bugs and must not be used.
      // When Fastmail enables JMAP calendars: re-enable the path, fix to match finalized spec,
      // do a parity pass with CalDAV implementation, and test against live Fastmail.
      // CalDAV tests should be structured so they can serve as a basis for JMAP tests later.

      case 'list_calendars': {
        const davClient = initializeCalDAVClient();
        if (!davClient) {
          throw new McpError(ErrorCode.InvalidRequest, 'CalDAV not configured. Set FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD in the environment or in ~/.fastmail-mcp/.env.');
        }
        // A collection that failed to list has no name and no type to put in a row, so it is
        // reported in a trailing note rather than a JSON field a caller could ignore (#136).
        const { calendars, brokenCollections } = await davClient.getCalendars();
        return {
          content: [{ type: 'text', text: `${toolJson(calendars)}${buildBrokenCollectionNote(brokenCollections, 'read')}` }],
        };
      }

      case 'list_calendar_events': {
        const { limit } = args as any;
        const davClient = initializeCalDAVClient();
        if (!davClient) {
          throw new McpError(ErrorCode.InvalidRequest, 'CalDAV not configured. Set FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD in the environment or in ~/.fastmail-mcp/.env.');
        }
        return { content: await listCalendarEventsTool(args, clampLimit(limit, 50, 100), davClient) };
      }

      case 'get_calendar_event': {
        const { eventId, occurrence } = args as any;
        if (eventId == null) {
          throw new McpError(ErrorCode.InvalidParams, 'eventId is required');
        }
        const davClient = initializeCalDAVClient();
        if (!davClient) {
          throw new McpError(ErrorCode.InvalidRequest, 'CalDAV not configured. Set FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD in the environment or in ~/.fastmail-mcp/.env.');
        }
        const { event, otherCopies, addressedByUrl, addressCollision, unreadableCopies, brokenCollections } = await davClient.getCalendarEventById(eventId, occurrence);
        // The `otherCopies` merge lives in calendarEventBody rather than here: it is a branch,
        // and a branch in this switch has no test harness (#101).
        const body = calendarEventBody(event, otherCopies, unreadableCopies);
        return {
          content: [{ type: 'text', text: `${toolJson(body)}${buildAmbiguousEventNote(otherCopies, addressedByUrl, addressCollision)}${buildUnusableCopiesNote(unreadableCopies)}${buildEtcGmtZoneNote([event])}${buildMalformedStructureNote([event])}${buildBrokenCollectionNote(brokenCollections, 'read')}` }],
        };
      }

      case 'create_calendar_event': {
        const { calendarId, title, description, start, end, location, timeZone, transparency, notify, reminders, recurrenceRule } = args as any;
        // Coerce BEFORE the size guard below, so it measures the real array rather than a
        // lenient client's JSON string, which would slip through unmeasured.
        const participants = coerceParticipants((args as any).participants);
        // Bound the text before anything serializes it. See ical-limits.ts.
        assertICalTextLimits({ title, description, location, participants });
        if (!calendarId || !title || !start || !end) {
          throw new McpError(ErrorCode.InvalidParams, 'calendarId, title, start, and end are required');
        }
        const davClient = initializeCalDAVClient();
        if (!davClient) {
          throw new McpError(ErrorCode.InvalidRequest, 'CalDAV not configured. Set FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD in the environment or in ~/.fastmail-mcp/.env.');
        }
        const result = await davClient.createCalendarEvent({
          calendarId, title, description, start, end, location, participants, timeZone, transparency, notify, reminders, recurrenceRule,
        });
        return { content: [{ type: 'text', text: `Calendar event created. Event ID: ${result.eventId}.${describeCreateCalendarEventResult(result)}${buildBrokenCollectionNote(result.brokenCollections, 'create')}` }] };
      }

      case 'update_calendar_event': {
        const { eventId, title, description, start, end, location, timeZone, transparency, notify, reminders, replaceReminders, occurrence, fromOccurrence, series, moveSeriesTo, recurrenceRule } = args as any;
        // Same coercion, ordering and bound as create_calendar_event. An omitted
        // participants stays undefined ("leave the attendees alone").
        const participants = coerceParticipants((args as any).participants);
        assertICalTextLimits({ title, description, location, participants });
        const clearFields = coerceStringArrayStrict((args as any).clearFields, 'clearFields');
        if (eventId == null) {
          throw new McpError(ErrorCode.InvalidParams, 'eventId is required');
        }
        const hasClearFields = Array.isArray(clearFields) && clearFields.length > 0;
        // timeZone and notify count as fields here so a call with only one reaches
        // updateCalendarEvent's own rejection, or for notify: true its one valid use,
        // instead of this generic message masking it.
        if (title === undefined && description === undefined && start === undefined && end === undefined && location === undefined && participants === undefined && timeZone === undefined && transparency === undefined && notify === undefined && reminders === undefined && replaceReminders === undefined && coerceRecurrenceRule(recurrenceRule) === undefined && !hasClearFields) {
          throw new McpError(ErrorCode.InvalidParams, 'At least one field to update must be provided (title, description, start, end, location, participants, timeZone, transparency, reminders, recurrenceRule, clearFields, or notify)');
        }
        const davClient = initializeCalDAVClient();
        if (!davClient) {
          throw new McpError(ErrorCode.InvalidRequest, 'CalDAV not configured. Set FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD in the environment or in ~/.fastmail-mcp/.env.');
        }
        const fields = { title, description, start, end, location, participants, clearFields, timeZone, transparency, notify, reminders, replaceReminders, occurrence, fromOccurrence, series, moveSeriesTo, recurrenceRule };
        const result = await davClient.updateCalendarEvent(eventId, fields);
        return { content: updateCalendarEventContent(result, buildBrokenCollectionNote(result.brokenCollections, 'write')) };
      }

      case 'delete_calendar_event': {
        const { eventId, occurrence, fromOccurrence, series, notify } = args as any;
        if (eventId == null) {
          throw new McpError(ErrorCode.InvalidParams, 'eventId is required');
        }
        const davClient = initializeCalDAVClient();
        if (!davClient) {
          throw new McpError(ErrorCode.InvalidRequest, 'CalDAV not configured. Set FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD in the environment or in ~/.fastmail-mcp/.env.');
        }
        const deleted = await davClient.deleteCalendarEvent(eventId, occurrence, notify, { series, fromOccurrence });
        return { content: deleteCalendarEventContent(deleted, buildBrokenCollectionNote(deleted.brokenCollections, 'write')) };
      }

      case 'respond_to_calendar_event': {
        const { eventId, response, occurrence, series } = args as any;
        if (eventId == null) {
          throw new McpError(ErrorCode.InvalidParams, 'eventId is required');
        }
        const davClient = initializeCalDAVClient();
        if (!davClient) {
          throw new McpError(ErrorCode.InvalidRequest, 'CalDAV not configured. Set FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD in the environment or in ~/.fastmail-mcp/.env.');
        }
        const { brokenCollections, ...answer } = await davClient.respondToCalendarEvent(eventId, response, { occurrence, series });
        return { content: [{ type: 'text', text: `${toolJson(answer)}${buildBrokenCollectionNote(brokenCollections, 'write')}` }] };
      }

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

      case 'set_email_memo':
        return { content: await setEmailMemo(args, initializeClient()) };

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

      case 'search_emails':
        return { content: await searchEmailsTool(args, clampLimit((args as any).limit, 20, 100), client) };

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

      default:
        throw new McpError(ErrorCode.MethodNotFound, `Unknown tool: "${describeUntrusted(name)}"`);
    }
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