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
import { EMAIL_SORT_VALUES, JmapClient, QueryResult } from './jmap-client.js';
import { ContactsCalendarClient } from './contacts-calendar.js';
import { BROKEN_COLLECTION_PHRASE, CALENDAR_MAX_OCCURRENCES_PER_SERIES, CALENDAR_UID_ECHO_LIMIT, CalDAVCalendarClient, TRANSPARENCY_VALUES, buildEtcGmtZoneNote, buildMalformedStructureNote, deleteCalendarEventContent, describeCreateCalendarEventResult, describeUpdateCalendarEventResult } from './caldav-client.js';
import { setDefaultTimezone } from './email-formatter.js';
import { buildBrokenCollectionNote, buildAmbiguousEventNote, buildUnusableCopiesNote, calendarEventBody, excludedCountPhrase, UNCONFIRMED_COUNT_PHRASE, NOT_EXCLUDED_PHRASE, buildAttachmentListContent, simplifyIdentity, formatDraftEmailResult, formatEditDraftResult, formatSendDraftResult, formatArchiveResult, formatLabelRemoval, formatBulkEmailResult, formatSavedAttachment } from './response-formatters.js';
import { coerceStringArray, coerceStringArrayStrict, coerceBool, LENIENT_BOOL_DESC, describeUntrusted, describeUntrustedAt, etcGmtOffsetNote, clampLimit, redactSecrets, redactedJson, toolJson, registerSecret, assertKnownParams, coerceParticipants, PathAccessError, InvalidInputError, resolveUsableTimezone, resolveConfiguredTimezone } from './coerce.js';
import { composeDraftEmail } from './draft-email-handler.js';
import { sendDraftAndMaintainKeywords } from './send-draft-handler.js';
import { editDraft } from './edit-draft-handler.js';
import { assertICalTextLimits, MAX_ICAL_FIELD_BYTES, MAX_ICAL_PARTICIPANTS, MAX_ICAL_TOTAL_BYTES } from './ical-limits.js';
import { readThread } from './thread-handler.js';
import { runBulkReadTest } from './bulk-test-handler.js';
import { listMailboxes, createMailbox, deleteMailbox } from './mailbox-handler.js';
import { createContactTool, getContactTool, updateContactTool, deleteContactTool, listContactsTool, searchContactsTool } from './contacts-handler.js';
import { listCalendarEventsTool } from './calendar-list-handler.js';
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
//     (caldav-client -> tsdav -> debug) evaluates before this module's body runs. This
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
    ? `blobId and emailId+attachmentId are ENABLED (FASTMAIL_ALLOW_BLOB_ATTACH=true): they read nothing off disk, and no size cap applies.`
    : `blobId and emailId+attachmentId are disabled until FASTMAIL_ALLOW_BLOB_ATTACH=true is set (restart to enable).`;
  const base =
    `Items { path | blobId | emailId+attachmentId, name?, contentType?, cid? }, each naming exactly one source: path (a local file, read and uploaded), blobId (content already in the account; name required), or emailId with attachmentId (a part of an existing message). ` +
    `${gate} ${blobGate} ` +
    `contentType defaults from the extension or the part's own type; one you give is sent as-is, right or wrong. ` +
    `Give an item a cid to embed it, referenced from htmlBody as <img src="cid:THE_CID">; an item nothing displays is still attached as an ordinary file, and the result says so. ` +
    `Local files are capped at ~25 MB each, ~45 MB in all; Fastmail's own limit governs the rest.`;
  if (!forEdit) return base;
  return base +
    ` These are ADDED to the draft's attachments; remove some with removeAttachments, or all with clearFields:['attachments'] (not in the same call as attachments).`;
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
        path: { type: 'string', description: 'SOURCE file to read off this machine and upload: within FASTMAIL_ATTACH_DIR, absolute or relative to it. (download_attachment\'s `path` is the opposite: a destination.) One of the three sources.' },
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
      ` CAN SEND MAIL: whether the server emails an attendee from this account (an invitation, an update, a cancellation) is set by \`notify\`; see it. That is the server's scheduling layer, not a compose tool, so it needs no send_draft call. ${omitted}` +
      ` Each entry is either an object { email, name? } or a bare email-address string (equivalent to { email }).` +
      ` An entry with any other key, a missing or non-string email, or a non-string name is rejected naming its position, e.g. participants[2] — nothing is silently dropped.` +
      ` The whole array may also be sent as a JSON string ('[{"email":"a@example.com"}]'), for clients that stringify structured parameters; a comma-joined list is NOT accepted.`,
  };
}

/**
 * How `calendarId` is matched, said ONCE for the two tools that take one: the read and the
 * write path resolve it through ONE function, so everything below holds on both (#173).
 * `update_calendar_event` takes no calendarId, so these two are the whole set.
 */
const CALENDAR_ID_MATCHING_DESC =
  'Takes either the calendar\'s `id`/URL from list_calendars or its display name, matched CASE-SENSITIVELY; ' +
  'surrounding whitespace is ignored on both sides, and list_calendars reports the trimmed name. ' +
  'A value matching no calendar is rejected naming ' +
  'the available calendars rather than answered with an empty result, and an empty or whitespace-only string is ' +
  'such a value. Calendars list_calendars does not show cannot be named here either, on a read or on a write. ' +
  'A DISPLAY NAME IS NOT UNIQUE: two calendars can carry one name (a shared calendar is named by whoever owns it), ' +
  'and a name matching more than one is REFUSED — on a read exactly as on a write — naming each match with its URL, ' +
  'rather than picking one or reading both. Pass that calendar\'s `id`/URL to get past it: a URL addresses exactly ' +
  'one collection, so the URL form is never ambiguous, even where some other calendar\'s display name is spelled as ' +
  'that URL.';

/**
 * What `eventId` accepts, on all three tools that take one, written once because all three
 * resolve the id through one lookup (#137). Appended to each tool's own eventId text rather
 * than replacing it: what a WRONG id costs differs per tool, and that part stays local.
 */
const CALENDAR_EVENT_ID_DESC =
  ' Accepts the event\'s `id` (its UID) or the `url` from a list_calendar_events row. BOTH FORMS ARE ALWAYS TRIED, ' +
  'never chosen between by the look of the value, so an event whose UID happens to be URL-shaped still resolves by its own id. ' +
  'A url is only ever resolved against THIS account\'s calendars: one pointing anywhere else names no record here, is never ' +
  'fetched, and comes back as not-found. An empty or whitespace-only value is rejected outright rather than searched for. ' +
  'THE WRITES NEED EVERY RECORD MATCHED TO THE ID WHOLE: its data, an event in it with a UID, its url and its entity tag. ' +
  'Where any of those is missing for a record matched by either form, update_calendar_event, delete_calendar_event and ' +
  'respond_to_calendar_event REFUSE the id, name that record and change nothing, offering a handle only where one reaches a record this server ' +
  'read whole. get_calendar_event names such a record as one it could not use, beside an event it could or in an error, ' +
  'except one the UID search matched that holds a different UID; it gives that record\'s url only where it lies inside its calendar. ' +
  'AN ID CAN NAME MORE THAN ONE RECORD: a UID is unique within one calendar, not across the account, so two calendars can ' +
  'hold the same id. Where they do, update_calendar_event, delete_calendar_event and respond_to_calendar_event REFUSE it outright and name every copy ' +
  'with its calendar and its `url`, rather than picking one; get_calendar_event answers with the FIRST copy, adds an ' +
  '`otherCopies` list naming the rest, and says so in a trailing "Note:" line. Pass a copy\'s `url` as eventId to act on ' +
  'that copy — a url that still has a record at it ADDRESSES exactly one, so it is not the ambiguous case, and ' +
  'get_calendar_event returns the record at it first. THE EXCEPTION FOR THE WRITES: where some OTHER record carries that ' +
  'url as its UID, list_calendar_events shows that record\'s id as this very url, so update_calendar_event, ' +
  'delete_calendar_event and respond_to_calendar_event refuse it, naming both records\' urls: pass the addressed record\'s own UID (the refusal ' +
  'quotes it) to act on that one, or the other record\'s url to act on the other. Where that UID does not reach the ' +
  'record alone (its UID is this same url, its UID is another resource\'s url, another record shares it, or a record ' +
  'matched to it did not come back whole), the refusal says so and offers no id. A url whose record has since been ' +
  'DELETED addresses nothing, so it falls back to being matched as a UID like any other id — and if two records carry ' +
  'it as their UID, that is ambiguous and the write tools refuse it. THE ACCEPTED CONSEQUENCE: whoever sends this ' +
  'account an invitation chooses the UID it arrives under, so a stranger can freeze an event\'s writes by minting a ' +
  'duplicate of an id they already know.';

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
  'A relative date is read as the local date it names, as a date-only value is: today, yesterday, tomorrow, or a ' +
  'whole number up to 9999 then d, w, m or y (7d, 2w, 3m, 1y) counted BACK from today in that zone; a leading + ' +
  'counts ahead (+7d), a leading - is the same as none, and months and years step the calendar, clamped to the ' +
  'month\'s last day. A trailing "Note:" line gives the instant each relative bound resolved to.';

// How both calendar reads show an RRULE (#257); `parseRecurrenceRule` in caldav-client.ts.
const CALENDAR_RECURRENCE_RULE =
  '`recurrenceRule` IS THE RRULE WRITTEN OUT, each field present only when the rule states it: `frequency` ("daily", "weekly", ...), `interval` (left out when 1), `byDay` (["monday", "1st monday", "last friday", "2nd-last friday"]), `byMonth` (["march", "march (leap)"]; numbered, up to 13, as ["13", "5 (leap)"] under an `rscale` other than gregorian), `byMonthDay`, `byYearDay`, `byWeekNo`, `byHour`, `byMinute`, `bySecond`, `bySetPosition` (numbers; a negative one counts from the end), `count`, `until` (shown like `start`: on the ' + CONFIGURED_TIMEZONE + ' clock, a date for an all-day series, a floating clock as written), `firstDayOfWeek` (left out when monday), `rscale` and `skip`. A rule this server cannot read whole (a part it does not know, a bad value, a part given twice, no FREQ, or both COUNT and UNTIL) comes back as stored in `unparsedRecurrenceRule` instead, with no `recurrenceRule`; the row is still a series.';

// How both calendar reads show a time (#257); `presentCalendarEvent` in caldav-client.ts.
const CALENDAR_READ_TIMES =
  `EVERY TIME IS SHOWN ON THE ${CONFIGURED_TIMEZONE} CLOCK. \`start\`/\`end\` is a plain local time in ${CONFIGURED_TIMEZONE} (2027-03-10T07:00:00, no offset, no Z) or a date-only (all-day) value, whatever zone the event is stored in; you never compute an offset. Exceptions: a time in the second pass of the hour repeated when daylight saving ends carries its offset (2027-04-04T02:30:00+10:00 in Sydney), because the plain time names the first pass; a time whose local year would fall outside 0001-9999 is shown in UTC with Z; and a series master stored in UTC, shown at its original date (a row carrying \`recurrenceRule\`, \`unparsedRecurrenceRule\` or \`recurrenceDates\`), keeps its UTC start (and a UTC end beside it) with Z, because its rule repeats that UTC time. An event stored in ${CONFIGURED_TIMEZONE}, in UTC or as all-day carries nothing more. Where a side is stored in another named zone, \`native\` gives the event's own clock: \`{ timeZone, start, end, endTimeZone }\`, holding only the sides stored that way, each by the same rule in that zone; \`timeZone\` names the zone of \`native.start\` (of \`native.end\` when only the end is there), and \`endTimeZone\` appears only when both sides are there in different zones (a flight departing one zone and landing in another). So on a server configured for Australia/Sydney, an event stored at 2027-03-10T09:00:00 in Pacific/Auckland reads \`start\` 2027-03-10T07:00:00 with \`native.start\` 2027-03-10T09:00:00. \`floating: true\` means \`start\` is FLOATING (RFC 5545 §3.3.5, stored with no zone at all, a different instant for every reader): its clock is shown as written, not converted, and so is \`end\` unless that has a zone of its own; \`endFloating: true\` means \`end\` alone is floating. \`unresolvedTimeZone\` names a zone this server cannot resolve (such as a Windows zone name) that \`start\` is stored in: \`start\`, and \`end\` unless it is stored differently, are then on THAT zone's clock, unconverted, not ${CONFIGURED_TIMEZONE}; \`unresolvedEndTimeZone\` says the same of \`end\` when its zone is another one. \`recurrenceId\`, which names one occurrence of a series, follows the same rule (a date stays a date, and a floating series' is its clock as written); it is the value delete_calendar_event's \`occurrence\` takes.`;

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
  lenientBool('Drafts are included by default; set true to omit them from results (and from the total count). (Note: get_thread differs on BOTH axes — it uses includeDrafts AND excludes drafts by default.)');
// What "excluded" means: JMAP's only exclusion operator, inMailboxOtherThan, is SOLELY-IN.
// Said plainly because the flag names ("include Trash") imply the opposite reading, under
// which a caller would conclude a cross-filed message must be missing and re-run.
const SOLELY_IN_CAVEAT =
  'Exclusion is "solely in": a message is withheld only when EVERY mailbox it is filed in is excluded, so one filed in both Trash and a normal folder is never withheld — it is already in the results and the withheld-count note does not count it.';
const INCLUDE_TRASH_DESC =
  lenientBool('Trash is excluded by default; set true to also include Trash in the results. ' + SOLELY_IN_CAVEAT);
const INCLUDE_SPAM_DESC =
  lenientBool('The Spam/Junk folder is excluded by default; set true to also include it in the results. ' + SOLELY_IN_CAVEAT);

const ASCENDING_DESC =
  lenientBool('Sort ascending instead of descending (default: false). The default is newest first for date/sentAt, largest first for size, and Z to A for from/to/subject; true reverses it. Messages with an equal key stay newest first either way.');

// Shared by list_emails and search_emails. Both tool descriptions must carry
// KEYWORD_MARK_CAVEAT, because the isAnswered/isForwarded descriptions point to it.
const IS_UNREAD_DESC = lenientBool('true = only unread; false = only read');
const IS_PINNED_DESC = lenientBool('true = only pinned/flagged; false = only un-pinned');
const IS_ANSWERED_DESC =
  lenientBool('true = only messages marked replied-to ($answered); false = only messages without that mark. false is not "awaiting my reply": it also matches your own sent mail, drafts and newsletters, so pair it with mailbox:"inbox". The mark is per stored copy (see the tool description).');
const IS_FORWARDED_DESC =
  lenientBool('true = only messages marked forwarded ($forwarded); false = only messages without that mark. The mark is per stored copy (see the tool description).');
const KEYWORD_MARK_CAVEAT =
  'isAnswered/isForwarded test a mark kept per stored copy: replying marks only the copy replied to, so other copies of that message (a duplicate delivery, a copy in another folder) and earlier messages in the thread still match isAnswered:false, and a reply sent by something that never sets the mark on this mailbox is not recorded (any client on this account that sets IMAP \\Answered does set it).';

const SORT_BY_DESC =
  'What to order results by (default: "date", the received time shown as `date`). "sentAt" is the send time the sender claims; it is returned only when named in fields. "size" is the whole message in bytes. "from"/"to" compare the first address\'s display name, or the address when it has none, ignoring case. "subject" uses the server\'s own subject ordering, which ignores leading Re:/Fwd:; the exact collation is the server\'s. A message with no From, To or Subject sorts as empty for that sort. Direction comes from ascending.';

// The reliability contract that makes silence trustworthy. The no-note guarantee leads as
// its own sentence (a skimming model must hit "no note => trustworthy" first).
//
// Each note is quoted through the phrase constants buildExclusionNote itself emits, never
// hand-copied: telling a caller to look for a string the server never prints reads to it
// as "no note", which is the one conclusion this contract exists to make safe. Only the
// lead sentence differs between the tools, because on search_emails the caller can have
// withheld messages itself.
const SCOPE_NOTE_ACTIONS =
  `A note saying "${excludedCountPhrase('Trash/Spam')}" means re-run (includeTrash:true / includeSpam:true, or mailbox:"trash"/"junk") to see those matches. ` +
  `A note saying "${UNCONFIRMED_COUNT_PHRASE}" or "${NOT_EXCLUDED_PHRASE}" means re-run to be sure. ` +
  'Setting mailbox searches only that folder (no note, by definition).';

const SCOPE_RELIABILITY_CONTRACT =
  'When you search the default scope (no mailbox set): NO note means nothing was withheld — no message filed ONLY in Trash/Spam matched this search, so do not re-run with includeTrash/includeSpam just to re-check the same query. ' +
  SCOPE_NOTE_ACTIONS;

// search_emails' scope arrays land on opposite sides of the disable rule, which a caller
// would guess wrong from symmetry. The lead sentence is qualified because excluding
// Trash/Spam through excludeMailboxes makes the unqualified promise literally false.
const SEARCH_SCOPE_RELIABILITY_CONTRACT =
  'When you search the default scope (no mailbox and no requiredMailboxes set): NO note means nothing was withheld beyond what you excluded yourself — no message filed ONLY in Trash/Spam matched this search, other than any Trash/Spam you named in excludeMailboxes, so do not re-run with includeTrash/includeSpam just to re-check the same query. ' +
  SCOPE_NOTE_ACTIONS +
  ' requiredMailboxes is an explicit scope too and turns the default exclusion and its note off the same way; excludeMailboxes does NOT — the default exclusion and its note stay on, minus any Trash/Spam role you excluded yourself.';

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
  ' Setting it searches exactly that mailbox (incl. Trash/Spam) and ignores the default Trash/Spam exclusion. A blank value is rejected rather than read as every mailbox; omit the parameter for that.';

// search_emails' `mailbox`, which is the one-element case of requiredMailboxes.
const SEARCH_MAILBOX_PARAM_DESC =
  MAILBOX_PARAM_DESC +
  ' It is exactly the single-mailbox shorthand for requiredMailboxes: mailbox:"X" and requiredMailboxes:["X"] are the same query, with no hidden difference. Passing both is allowed — they fold into one intersection (the message must be in all of them).';

// The two multi-mailbox scope arrays (#26).
const SCOPE_ARRAY_REJECT_DESC =
  ' Any entry that fails to resolve rejects the whole call (no widened search runs), and the error names every failing entry at once. Every entry must be a string; a non-string entry is rejected by index.';

const REQUIRED_MAILBOXES_PARAM_DESC =
  'Mailboxes the message must be filed in — ALL of them (they intersect: each entry is a separate condition, so a message in only some of them does not match). ' +
  'Use it to find mail carrying several labels at once. Each entry: ' + MAILBOX_REF_FORMS + SCOPE_ARRAY_REJECT_DESC +
  ' Setting this is an explicit scope, so like mailbox it turns OFF the default Trash/Spam exclusion and its note — the folders you named are the scope. mailbox is its single-mailbox shorthand, and passing both intersects them.';

const EXCLUDE_MAILBOXES_PARAM_DESC =
  'Mailboxes to exclude — but read this first: it maps to JMAP\'s inMailboxOtherThan, which is SOLELY-IN. A message is hidden only when EVERY mailbox it is filed in is in this list, so a message in Inbox plus an excluded label is still returned. ' +
  'Nothing here offers strict exclusion: JMAP has no filter for "not in this mailbox", so absolute exclusion means filtering the returned results yourself. ' +
  'Each entry: ' + MAILBOX_REF_FORMS + SCOPE_ARRAY_REJECT_DESC +
  ' These entries are UNIONED with the default Trash/Spam exclusion into one excluded set rather than applied as a second, separate condition. That is deliberate and strictly stronger: a message filed in {Trash, an excluded label} is hidden by the union, though neither exclusion on its own would hide it. ' +
  'Excluding mailboxes does NOT disable the default Trash/Spam exclusion or its note (unlike mailbox and requiredMailboxes) — except that naming Trash or Spam here takes that role out of the default set, so the note stops prescribing includeTrash/includeSpam, which could not override your own exclusion. ' +
  'May be combined with requiredMailboxes: the query then reads "in every required mailbox, and in at least one mailbox outside the excluded set".';

// The mailbox a draft is filed into, shared by nothing else: draft_email's mode:'new' is
// the only place that picks a save destination without moving anything.
const DRAFT_MAILBOX_PARAM_DESC =
  'Mailbox to save the draft into; defaults to the mailbox with the drafts role. It sets no From ' +
  'or recipients. A DRAFT SAVED ANYWHERE BUT DRAFTS CANNOT BE SENT until it is moved back there ' +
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
// edit that reports success while changing nothing.
//
// WHAT AN EMPTY WHOLE VALUE MEANS IS NOT SAID HERE, and must not be: the answer differs
// between the eight parameters (draft_email reads it as absence, edit_draft refuses it), so
// each tool says it once. So does the entry syntax, on each tool's `to`.
const RECIPIENT_LIST_STRICT_DESC =
  ' A value that cannot be read as a list of addresses rejects the whole call naming this parameter; it is never ignored. A non-string or blank entry is rejected by index.';

// The denial is spelled out: a caller who has just read the comma-separated form on a sibling
// parameter is exactly the one who will try it here.
const LENIENT_OBJECT_LIST_DESC =
  ' Accepts an array, or a JSON-encoded array as one string; a comma-joined string is NOT accepted.';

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
  'Use `roles` to tell where a message is filed — stable lowercase JMAP roles: inbox, archive, sent, drafts, trash, junk (junk is the role of the folder shown as "Spam"; there is no "spam" role). `mailboxes` holds folder display names, which the user can rename, so do not identify a folder by a `mailboxes` name (a custom folder can even be named "Trash"). `roles` and `mailboxes` describe the SAME set of mailboxes the message is in (a message can be in several at once) but are NOT positionally aligned — a custom folder appears in `mailboxes` with no `roles` entry — so test membership (roles.includes("trash")), never roles[0] or roles[i] vs mailboxes[i]. Separately, the is* flags (isRead/isFlagged/isDraft/isAnswered/isForwarded) are status, not location: isDraft and a drafts role normally agree, and when they diverge (a draft filed in Trash gives isDraft:true with roles:["trash"]) both are still correct. isAnswered/isForwarded appear only when true. Simplified-only — raw=true returns the underlying JMAP keywords and opaque mailboxIds.';

// Shared by the compact-listing read tools. Names the trap behind #59: concluding from a
// `preview` and a large `size` that the body's content was absent, without get_email.
const PREVIEW_SIZE_DESC =
  '`preview` is a truncated snippet (~256 chars max), NOT the full body. `bodyTextSize` is the full body size in bytes (it includes quoted history, so treat it as an upper bound). A message with no plain-text part carries `bodyHtmlSize` instead, the HTML\'s size in bytes; get_email reads that HTML as converted text, except on a draft, whose HTML it returns as HTML. When bodyTextSize or bodyHtmlSize is much larger than the preview, fetch get_email before concluding content is absent. `size` is the whole-message size including attachments and inline images, so it is NOT a body-length proxy.';

// The hand-rolled threading hazard, stated on draft_email's inReplyTo; references points to
// it. The splinter behaviour was observed (#68).
const THREAD_SPLINTER_DESC =
  'THREADING HAZARD: Fastmail also threads by subject. A draft carrying these headers under a subject that does not match the thread\'s gets a new thread, later drafts replying to the same message join that one even with the right subject, and deleting the drafts does not undo it. It shows only in the Fastmail UI (recipients thread normally, and sending resolves it). To reply on a thread, prefer mode:\'reply\'.';

// The `fields` projection: one sentence in the tool description (why you would reach for
// it), the full contract in the parameter description. (#69, #79)
const FIELDS_TOOL_DESC =
  'Use `fields` to return ONLY the fields you need (e.g. fields:["id","subject","from","date","threadId"]) when the default shape would be too large for one response.';

const SENT_AT_DESC =
  'sentAt is the send time the SENDER claims, taken from the message\'s Date header and rendered like date; the server does not verify it, so it can be wrong or forged. date is when Fastmail received the message.';

const LIST_SENT_AT_DESC =
  SENT_AT_DESC + ' On this tool the simplified output carries sentAt only when named in fields, e.g. fields:["id","date","sentAt"].';

const FIELDS_PARAM_DESC =
  'Return ONLY these simplified fields, e.g. ["id","subject","from","date","threadId"] for a headers-only sweep. Response size otherwise depends on what is in the mailbox (thread references and previews dominate a wide listing), so this is the way to keep a many-message read inside one response instead of splitting it into several. Names must match the simplified field names EXACTLY (camelCase); an unknown name is rejected with the full valid list rather than silently returning nothing. Omit the parameter for the default shape - an empty array is rejected. Cannot be combined with raw:true (raw returns untransformed JMAP, whose field names differ). A field a message does not have is simply absent, so a narrow projection can come back as {}. Any field needing the full-message fetch (bodyText, bodyTextFromHtml, bodyHtml, attachments, forwardedMessageId, sourceEmailId) is a valid name on list_emails/search_emails but is never populated there — those results carry hasAttachment, isForwarded and bodyTextSize (bodyHtmlSize on a message with no plain-text part, which a projected bodyTextSize brings along there and on a default get_thread) instead; fetch get_email for the rest. sentAt is left out of simplified list_emails/search_emails results unless named here. Selecting `mailboxes` or `roles` also emits `unresolvedMailboxIds` in the rare case an id could not be resolved, so a partial location is never hidden. On get_thread, `bodyText` IS populated when includeBodies:true (`bodyHtml` never is). On get_email and get_thread, a projected bodyText keeps its signals (bodyTextFromHtml/quotedBytesStripped/quotedStripSkipped/bodyTextUnavailable) uninvited — without them a stripped body would read as verbatim — and beside bodyTextFromHtml or bodyTextUnavailable it keeps bodyHtmlSize too.';

function fieldsSchemaProperty() {
  return {
    type: ['array', 'string'],
    items: { type: 'string' },
    description: FIELDS_PARAM_DESC + LENIENT_LIST_DESC,
  };
}

// Paging: one sentence in each tool description, the full contract in the parameter
// description. (#51)
const POSITION_TOOL_DESC =
  'Results are one page: the summary line gives the total number of matches and, while more remain, a `nextPosition` to pass back as `position`. No `nextPosition` means you have seen every match.';

const POSITION_PARAM_DESC =
  'Skip this many results before returning the page — a 0-based offset into the full match set, and the way to read past this tool\'s `limit` cap (e.g. limit:50, then position:50, position:100). Take the value from the previous response\'s `nextPosition` rather than computing it: it is the position the server actually served plus what it actually returned, so a short final page ends the listing instead of advertising another one. Every response states the total match count; `nextPosition` appears only while more results remain. All filters (including the default Trash/Spam exclusion) are applied server-side to every page, so paging never changes what matches; pass the same filters, sortBy and ascending on every page, since the offset counts into the order they define. The Trash/Spam withheld-count note describes the WHOLE match set, not the page: the same count repeats on every page, so never add up the notes across pages. Omit it, or pass 0, for the first page. A position past the end is not an error — it returns an empty page alongside the real total, so you can see you overshot. Must be a whole number, 0 or greater: a negative value is rejected (JMAP would read it as counting back from the end; to read from the other end use ascending:true) and so is a fraction.';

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
  'Attachment entries carry two extra keys for embedded images. isInline:true means EITHER the server routed the part into the message body OR the sender marked it Content-Disposition: inline — so it covers body-displayed images, and also an ordinary file the sender merely labelled inline. `cid` is that part\'s Content-ID: the value a cid: reference in the HTML body points at, and the handle download_attachment accepts as cid:<value>; a part the body actually references has one. Both keys are omitted when they do not apply (isInline never appears as false). Both are SENDER-DECLARED metadata, exactly like `name` and `contentType`: a sender chooses whether a part is marked inline and what it is called, so isInline is a rendering hint, never a reason to treat a part as harmless or to skip inspecting it.';

// Shared by every tool that shows a caller a Content-ID this server manages (get_email,
// get_email_attachments). The value looks stable within one response, which is why it
// needs saying. (#13)
const MINTED_CID_NONDURABILITY =
  'Server-managed identifiers for quoted images belong to one stored message: they survive edits that keep referencing them, but a fresh reply or forward of the same original mints different ones — so pass an identifier back only from the message you just read, and never author one.';

// The bound on what a quoted or forwarded body pulls along with it, stated on draft_email
// because it is a bytes-out disclosure. Reply and forward differ only in the escape hatch
// they offer — omit {{quote}}, or ride as .eml — never in the bound itself (#13).
const CARRIED_IMAGE_BOUND_DESC =
  'A part is carried when the original\'s body references it and its sender declared it an image (image/*); that type is not verified, and there is no size or count limit.';

const SIGNATURE_IS_SIGN_OFF_DESC =
  '{{signature}} IS the sign-off: it expands to the identity\'s signature, closing line included ("Kind regards," and the name), so write no closing line of your own above it unless list_identities shows a signature without one.';

const JOIN_RESULT_DESC =
  'THE RESULT SHOWS EACH JOIN: the lines around every inserted block, and the spacing there (blank lines in text, the markup either side in html). Check it for a closing line of yours above the signature, spacing unlike the canonical shape, the signature below the history, and prose below {{forward}}. Join lines are display text, never input for bodyEdits.find; to repair a join, pass the result\'s bodyHash to edit_draft with bodyEdits.';

// Shared by the reads that fetch no attachment parts (list_emails, search_emails, default
// get_thread). Without it, hasAttachment:false reads as "no images". (#13)
const COMPACT_ATTACHMENT_DESC =
  'These results carry hasAttachment but never the attachment entries themselves, and hasAttachment is a server heuristic that deliberately ignores small decorative images — so a message whose only picture is embedded in its body can read as hasAttachment:false here. Fetch get_email (or get_thread with includeBodies) to see the actual parts.';

// Shared by get_email and get_thread (#73).
const STRIP_QUOTED_DESC =
  'Remove quoted reply history from bodyText, including one converted from HTML, so a long thread is not re-read at every quote depth. Opt-in; the default output is verbatim. ' +
  'Detection is deliberately conservative and covers the conventional markers only: leading ">" quote runs (including nested ">>"), an "On <date>, <someone> wrote:" attribution directly above such a run, an Outlook From:/Sent:/To:/Subject: header block, and "-----Original Message-----". An unrecognised shape is returned UNCHANGED rather than guessed at. ' +
  'Read the result from the signals: `quotedBytesStripped` is how many bytes went, and 0 means no marker matched and the body is whole (do not re-fetch to check); `quotedStripSkipped` instead means there was no text body to strip (bodyTextUnavailable says why). ' +
  'Applies to `bodyText` only — a `bodyHtml` returned alongside it is NOT stripped. Cannot be combined with raw (raw is unmodified JMAP). ' +
  'Stripping can also over-reach, because these markers are conventions rather than syntax: a leading ">" is equally a markdown blockquote or a pasted shell prompt, a pasted email header block (From: with an address, plus To:/Sent:/Subject:) is treated as a quoted section and cuts to the end of the message, and a FORWARDED message\'s content sits below the same "-----Original Message-----" marker, leaving only the covering note. So treat a `quotedBytesStripped` that looks too large for the message as the cue to re-read that message without the flag.';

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
  'This REPLACES the whole mailbox membership, removing every other label and folder. ' +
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
          'If the mailboxes changed since the tool read them (new mail arriving counts), nothing is deleted; retry. A WARNING says so if the server destroyed the mailbox while it held mail or had a role.',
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
        description: 'List recent emails across all mailboxes (or one, via mailbox). Trash and Spam are excluded by default (set includeTrash/includeSpam to include them); drafts are included (set excludeDrafts to omit them). Set mailbox to scope to a single mailbox (incl. Trash/Spam), which ignores the default exclusion. isUnread, isPinned, isAnswered and isForwarded narrow the results to mail with or without those marks, as on search_emails; each is ANDed with mailbox and with the default exclusion, so the withheld-count note counts only matching mail. ' + MEMO_FIELD_DESC + ' ' + KEYWORD_MARK_CAVEAT + ' ' + SCOPE_RELIABILITY_CONTRACT + ' One mailbox is all this tool scopes to: to intersect several mailboxes or exclude some, use search_emails (requiredMailboxes / excludeMailboxes) with no query. Pass a small limit (e.g. 10) for a quick "what\'s new" look; a larger one to work through a folder. Results come newest first; sortBy orders them by sentAt, size, from, to or subject instead, e.g. sortBy:"size" with a mailbox for the largest messages in that folder. This is not an arrivals feed: "all mailboxes" means every folder except Trash and Spam, so Sent copies, drafts and custom folders come back alongside newly received mail — pass mailbox:"inbox" for delivered mail only. Returns simplified format (metadata + preview, no bodies). Use raw=true for original JMAP response. For email bodies, use get_email. The date field is rendered in local time with a UTC offset (e.g. 2026-03-02T08:00:00+10:00), not UTC; raw=true returns the canonical JMAP UTC time. ' + LIST_SENT_AT_DESC + ' ' + LOCATION_FIELDS_DESC + ' ' + PREVIEW_SIZE_DESC + ' ' + COMPACT_ATTACHMENT_DESC + ' ' + FIELDS_TOOL_DESC + ' ' + POSITION_TOOL_DESC,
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
            fields: fieldsSchemaProperty(),
            raw: {
              type: ['boolean', 'string'],
              description: lenientBool('Return original JMAP response instead of simplified format'),
            },
          },
        },
      },
      {
        name: 'get_email',
        description: 'Get a specific email by ID. Returns simplified format with plain text body (HTML omitted, bodyHtmlSize hint provided, in bytes). A message with no non-empty plain-text body is read as its HTML converted to text, links kept as "text [address]". bodyTextFromHtml: true means this server converted the HTML to text; the original HTML (bodyHtmlSize bytes) is available with fields:["bodyHtml"]. When no bodyText can be returned, bodyTextUnavailable is a sentence saying why (HTML with no readable text, a draft with no plain-text body, or no body at all), which a projected bodyText keeps. Drafts are never converted: an HTML-only draft returns its HTML as bodyHtml, even without verbose. Only use verbose=true if you specifically need the HTML body — it can be very large for marketing emails. Use raw=true for original JMAP response. ' + MEMO_FIELD_DESC + ' Set stripQuoted=true to drop quoted reply history from bodyText when reading a message deep in a long thread (the quoted tail is duplicated from earlier messages). The date field is rendered in local time with a UTC offset (e.g. 2026-03-02T08:00:00+10:00), not UTC; raw=true returns the canonical JMAP UTC time. ' + SENT_AT_DESC + ' ' + LOCATION_FIELDS_DESC + ' ' + UNION_SCOPE_DESC + ' ' + INLINE_PAIR_DESC + ' ' + MINTED_CID_NONDURABILITY + ' READING A DRAFT ALSO RETURNS bodyHash, the token edit_draft requires before it will write or clear that draft\'s body. This is the only READ that issues one — the draft_email result and a successful body edit\'s result also hand back the hash for your next edit of the same draft, so a run of edits does not need a read between each pair. When a hash cannot be issued the read returns bodyHashWithheld saying why — never silence. Two of the reasons name the read that would issue one, because the response simply did not show the whole stored body: a read that did not return every body part the draft carries, or stripQuoted:true (which returns a shortened body). The first includes a DEFAULT read of a draft with both a text and an HTML part, since the default returns bodyText alone; read it with fields:["bodyText","bodyHtml","bodyHash"] or verbose:true. The other three say to recreate the draft instead, because a hash for it could never be spent: a part the server returned truncated or with an encoding problem, a body part no read returns at all (one whose declared type does not match the body list it sits in), and a body that puts two parts of the same text type in one list — a layout edit_draft refuses every edit of. raw:true returns neither field, and get_thread never issues one, so read the draft here before editing it unless you hold the hash a draft_email or edit_draft result handed back. ' + FIELDS_TOOL_DESC + ' On this tool fields:["bodyHtml"] returns the HTML body ALONE (no verbose needed, no metadata, no plain-text copy) — the way to read a large HTML draft without the rest of the message pushing the response past the output limit. A projection that names a body field, or bodyHash itself, brings bodyHash/bodyHashWithheld along unasked, so a projected body never arrives with the token silently missing. It is the withheld reason that arrives when the projection is too narrow to return the whole body — a draft this server wrote stores a plain-text fallback alongside its HTML, so fields:["bodyHtml"] on one of those withholds and names fields:["bodyText","bodyHtml","bodyHash"] as the read to make instead.',
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'ID of the email to retrieve',
            },
            verbose: {
              type: ['boolean', 'string'],
              description: lenientBool('Include HTML body in response. WARNING: can produce very large responses (50K+ chars) for marketing/rich emails. Only use when HTML content is specifically needed.'),
            },
            fields: fieldsSchemaProperty(),
            stripQuoted: {
              type: ['boolean', 'string'],
              description: lenientBool(STRIP_QUOTED_DESC),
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
        description: 'Compose a draft: a new message, a reply or a forward (see mode); the only tool that composes one. IT ALWAYS SAVES A DRAFT AND NEVER SENDS: review it, then send it with send_draft. (A calendar write can also make the server email an event\'s attendees from this account; see `notify` on the calendar write tools.) ' +
          'NOTHING IS PLACED WITHOUT ITS TOKEN: {{signature}} places the sign-off, {{quote}} a reply\'s history and {{forward}} a forward\'s, so a reply without {{quote}} is stored without the conversation (the result says so). Each mode takes only its own history token. ' + SIGNATURE_IS_SIGN_OFF_DESC +
          ' Tokens expand once, at write: the stored draft is the finished message and holds no token. A block goes at the token\'s exact position with nothing added around it, so the spacing is yours. The canonical shape puts the sign-off above the history with one blank line (text) or one empty block (HTML) between, e.g. a reply htmlBody "<p>Agreed, Friday works.</p><div>{{signature}}</div><div><br></div>{{quote}}"; a forward is the same with {{forward}}, and a new message ends at the signature. ' + JOIN_RESULT_DESC +
          ' The result carries bodyHash for edit_draft, or bodyHashWithheld saying why not. ' +
          'Put tokens between elements: the scan is raw text, so a token inside an attribute, comment or non-text element expands THERE. Put each token in both parts, or supply one part: an htmlBody alone gets a text alternative derived from it, a textBody alone ships no HTML. {{ quote }} with inner spaces is the token, and {quote} with single braces is plain text; a near-miss spelling or a repeated token is refused. To write the braces as text, escape them ("\\\\{{" in JSON); the backslash is consumed only before signature, quote or forward. A stripQuoted read of a forward hides any prose placed below {{forward}}; below {{quote}} it survives. ' +
          'A REPLY IS REPLY-ALL BY DEFAULT and also carries the original\'s Bcc; naming to or cc turns both carries off (see to, cc and bcc). The result reports the to, cc and bcc stored. ' +
          'On send, send_draft marks exactly the copy given as originalEmailId answered or forwarded; a forward of an original with no usable Message-ID cannot be marked, and the result says so. ' +
          'Quoted and forwarded HTML is sanitised (scripts, styles and event handlers removed; remote images kept) and re-sent under your From. IMAGES THE ORIGINAL DISPLAYED ARE RE-SENT to this draft\'s recipients, so a reply or forward can send image data you never attached. ' + CARRIED_IMAGE_BOUND_DESC +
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
              description: 'mode:\'reply\' and mode:\'forward\' only, and REQUIRED on both: the ID of the message being replied to or forwarded. Refused on mode:\'new\'.',
            },
            to: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'Recipients. Required on a forward. On a reply it defaults to the original\'s Reply-To, else its From, and NAMING to TURNS REPLY-ALL OFF: no cc or Bcc is carried, so pass it to answer one person and omit it to answer everyone. On every recipient field here an empty value ([] or "") counts as omitted. Each entry is "Name <email>" or a bare address; in a comma-separated string, quote a display name that holds a comma ("Smith, John" <john@example.com>).' + LENIENT_LIST_DESC + RECIPIENT_LIST_STRICT_DESC,
            },
            cc: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'CC. On a reply it defaults to REPLY-ALL: the original\'s To and CC, minus your own identities and anyone already in to, deduplicated, and left out when nobody remains. That default runs only when you name neither to nor cc; naming cc turns off the cc and Bcc carry, while an absent to still defaults. Entries, and an empty value, as `to`.' + LENIENT_LIST_DESC + RECIPIENT_LIST_STRICT_DESC,
            },
            bcc: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'BCC. On a reply it defaults to the original\'s own Bcc list, whole and in order (your identities and anyone in to or cc are not removed), whenever the original carries a Bcc header, wherever it came from. Received mail normally has none, so this is usually your own sent copy: read the BCC the result reports. That default runs only when you name neither to nor cc; naming bcc replaces the carried list and leaves the to and cc defaults running. Entries, and an empty value, as `to`.' + LENIENT_LIST_DESC + RECIPIENT_LIST_STRICT_DESC,
            },
            from: {
              type: 'string',
              description: 'Sender; defaults to the account\'s primary address. A bare address or "Name <email>": the address must match one of your verified identities, and it picks whose signature {{signature}} expands to. The name is not checked and is written as given; without one, the identity\'s configured name is used. A WILDCARD identity ("*@example.com") cannot send as its pattern: passing the pattern is refused, and so is omitting from when the default identity is a wildcard. Name a concrete address in its domain, which the wildcard still verifies and signs; give your own display name too, or every address in the domain carries its one configured name.',
            },
            replyTo: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'Reply-To addresses (replies go here instead of to the sender). Entries, and an empty value, as `to`.' + LENIENT_LIST_DESC + RECIPIENT_LIST_STRICT_DESC,
            },
            mailbox: {
              type: 'string',
              description: 'mode:\'new\' only. ' + DRAFT_MAILBOX_PARAM_DESC,
            },
            subject: {
              type: 'string',
              description: 'Optional. A reply inherits "Re: <original subject>" and a forward "Fwd: <original subject>", never doubled ("Re[2]:" and "RE :" count as prefixed); a blank one counts as omitted. A changed subject detaches the draft from its conversation in the Fastmail UI until it is sent; recipients still thread. A mode:\'new\' subject starting "Re:", "Fwd:" or "Fw:" is stored as written with a NOTE, since mode:\'new\' writes no threading headers: use reply or forward with originalEmailId, or pass inReplyTo/references (which silences the note).',
            },
            textBody: {
              type: 'string',
              description: 'Plain-text body, for a plain message or as your own text alternative beside htmlBody. A text-only reply or forward cannot show the original\'s images: a reply drops them, a forward attaches them (not with includeOriginalAttachments:false), and the result says which. A CDATA section is refused.',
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
              description: lenientBool('mode:\'forward\' only: attach the original whole, byte for byte, as a .eml instead of inline (default false). IT EXPOSES THE FULL HEADERS: the Received chain, authentication results and, for a message from Sent, any Bcc recipients, which an inline forward would not. Use it instead of {{forward}}, not with it. With no body of yours, "Forwarded message attached." is written.'),
            },
            includeOriginalAttachments: {
              type: ['boolean', 'string'],
              description: lenientBool('mode:\'forward\' only: carry the original\'s regular attachments (default true; with asAttachment they ride inside the .eml). Images the forwarded block displays are carried regardless.'),
            },
            attachments: attachmentsSchemaProperty(false, "NEW attachments to add (a forward carries the original's own; see includeOriginalAttachments). "),
          },
          required: ['mode'],
        },
      },
      {
        name: 'edit_draft',
        description: 'Edit a draft. Only the fields you pass change; an empty value is refused, so name a field in clearFields to clear it (a cleared draft may not be sendable). ' +
          'THE BODY YOU SUPPLY IS STORED EXACTLY AS WRITTEN: nothing is appended, removed or recognised in it. To keep a reply\'s quote or a forward\'s block, hand the whole body back with your edits made in it; A BODY SENT WITHOUT THE QUOTE DROPS IT, with no warning. bodyEdits changes part of the body without handing the rest back. The one exception is expandSignature:true. A mistyped {{...}} token is stored as written, braces showing, and noted, not refused (see expandSignature). ' +
          'An edit that writes or clears a body needs bodyHash, which proves your copy is current; a wrong or missing one is refused. Metadata-only edits (subject, recipients, attachments) need none and leave the bodies alone, though an attachment edit can make a hash you hold stale: the next body edit is then refused, and you re-read. ' +
          'The text body is a fallback of the HTML: an htmlBody-only edit regenerates it, discarding a custom textBody (the result says so); a textBody-only edit, or clearing textBody, while htmlBody exists is refused; clearing htmlBody makes the draft plain text, and htmlBody on a text-only draft makes it HTML. A forward draft stays one through every edit (see clearFields). ' +
          'EACH EDIT CREATES A REPLACEMENT DRAFT WITH A NEW ID and destroys the old one, as the Fastmail web app does. THE REPLACED DRAFT IS NOT RECOVERABLE: nothing goes to Trash, so a body you replace is gone. Threading headers, attachments and keywords carry over. A draft filed outside Drafts is edited in place there; one in Trash is refused. ' +
          'A body edit\'s result gives the saved body sizes, noting a text part derived from the html, and the bodyHash for your next edit. When it withholds the hash it says why: re-read after an edit whose body is text derived from html or whose read-back failed; recreate the draft when its body is one no hash can be spent on (a part flagged truncated or with an encoding problem, a body part no read returns, or two parts of one text type in a list). ' +
          'Embedded (cid:) images: one the edited body still displays keeps its identifier; one it no longer displays is removed if this server put it there, and otherwise BECOMES A REGULAR ATTACHMENT; the result says what stays embedded. A body part that is neither text nor a carriable image, audio, video or message, or two interleaved parts of one text type, cannot be rebuilt and is refused: recreate the draft.',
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
              description: 'Replacement recipients. Each entry is "Name <email>" or a bare address; in a comma-separated string, quote a display name that holds a comma ("Smith, John" <john@example.com>).' + LENIENT_LIST_DESC + RECIPIENT_LIST_STRICT_DESC,
            },
            cc: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'Replacement CC. Entries as `to`.' + LENIENT_LIST_DESC + RECIPIENT_LIST_STRICT_DESC,
            },
            bcc: {
              type: ['array', 'string'],
              items: { type: 'string' },
              description: 'Replacement BCC. Entries as `to`.' + LENIENT_LIST_DESC + RECIPIENT_LIST_STRICT_DESC,
            },
            from: {
              type: 'string',
              description: 'Replacement sender: a bare address or "Name <email>", the address matching one of your verified identities (the name is not checked). A name you write wins; a bare address keeps the draft\'s stored name, or, for an address the draft holds no name for, writes that identity\'s. A display name can be replaced, never removed. Omitting from keeps the draft\'s address and its name (or writes that identity\'s name where the draft holds none), wildcard identity or not; only a draft with no From while the default identity is a wildcard ("*@example.com") is refused, and so is passing the pattern itself: give a concrete address in its domain.',
            },
            subject: {
              type: 'string',
              description: 'Replacement subject. A "Re:", "Fwd:" or "Fw:" subject on a draft with no threading headers draws a NOTE: an edit cannot add them, so to thread, compose a new draft with draft_email in reply or forward mode and delete this one.',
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
                  find: { type: 'string', description: 'REQUIRED. The exact text to replace, as the stored body holds it; must occur exactly once. Never trimmed.' },
                  replace: { type: 'string', description: 'REQUIRED. What to put in its place, stored as written; an empty string deletes the match.' },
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
              description: 'Replacement Reply-To addresses (replies go here instead of to the sender). Entries as `to`.' + LENIENT_LIST_DESC + RECIPIENT_LIST_STRICT_DESC,
            },
            expandSignature: {
              type: ['boolean', 'string'],
              description: lenientBool("Expand a {{signature}} in the body this edit writes, or in a bodyEdits replace, into the identity's sign-off. OFF BY DEFAULT: without it the body is stored character for character, {{signature}} included, so a placeholder planted in quoted text never triggers a rewrite. " + SIGNATURE_IS_SIGN_OFF_DESC + " Put it where your message ends: canonically above the history you hand back, with one blank line (text) or one empty block (HTML) between, e.g. htmlBody \"<p>Agreed, Friday works.</p><div>{{signature}}</div><div><br></div>\" then the quoted original. The block goes at the token with nothing added around it, so the spacing is yours. " + JOIN_RESULT_DESC + " With true, no {{signature}}, or the same token twice in a part, is refused; put it in both parts, or supply one (an htmlBody alone gets a derived text part, a textBody alone ships no HTML). A signature showing an embedded (cid:) image is refused in an html body unless an attachments item supplies that cid. {{quote}} and {{forward}} never expand here: they are stored as typed. A NEAR-MISS ({{Signature}}, {{{signature}}}) OR A {{...}} NAMING NO TOKEN ({{sig}}) IS STORED AS WRITTEN, braces showing, and noted rather than refused, flagged or not. Notes name only what THIS edit added: anything the stored body already held passes in silence, and each spelling is named once per edit. To store the braces as text under this flag, escape them (\"\\\\{{\" in JSON): the backslash is consumed and a bare {{signature}} stored, which expands again only on a later flagged edit; an escaped {{quote}} or {{forward}} keeps its backslash. Unflagged, an escape is stored as written, backslash included."),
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
              description: LENIENT_LIST_DESC.trimStart() + " Fields to clear: to, cc, bcc, replyTo, subject, textBody, htmlBody, attachments, forwardedMessageId (not from), none also passed as a value. Clearing a body needs bodyHash. attachments takes off every part, embedded images included, and is refused while the surviving body still shows one. forwardedMessageId DE-FORWARDS the draft, so send_draft will not mark the original forwarded (on a forward draft its recorded sourceEmailId goes too); it leaves the forwarded block in the body, and deleting that block alone does not de-forward.",
            },
          },
          required: ['emailId'],
        },
      },
      {
        name: 'send_draft',
        description: 'Send an existing draft. This is the ONLY tool that sends a composed message; a calendar write can also make the server email an event\'s attendees or organizer (an invitation, an update, a cancellation or a reply), see `notify` on create_calendar_event, update_calendar_event and delete_calendar_event. The draft needs recipients and a From that is a real address, not a wildcard pattern ("*@example.com"); edit it with an explicit from first. ' +
          'IT MUST BE IN THE DRAFTS FOLDER: a draft moved anywhere else is refused, saying where it is; move it back with move_email. A draft in Drafts that also carries a label sends and KEEPS the label: the send swaps Drafts for Sent and leaves every other label and any Inbox membership. Drafts and Sent are found by role, not name; with either missing it refuses before sending, as it does for a draft whose filing cannot be read. ' +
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
        description: 'Search emails. Provide a free-text query matched across subject, body, and participants (plain words — NOT operator syntax: "from:alice" is matched literally; for structured matching use this tool\'s own from/to/cc/bcc/subject params). All filters combine with AND. Trash and Spam are excluded by default (deleted mail lives in Trash; set includeTrash/includeSpam to include them); drafts are included. Set mailbox (incl. Trash/Spam) to search exactly that mailbox, which ignores the default exclusion; requiredMailboxes/excludeMailboxes scope across several mailboxes at once. ' + MEMO_FIELD_DESC + ' ' + KEYWORD_MARK_CAVEAT + ' ' + SEARCH_SCOPE_RELIABILITY_CONTRACT + ` Recovery example: if a search returns a "2 ${excludedCountPhrase('Trash/Spam')}" note, re-run with includeTrash:true (or mailbox:"trash") to find the deleted message.` + ' Returns simplified format (metadata + preview, no bodies); use raw=true for original JMAP, get_email for bodies. The date field is local time with a UTC offset (raw=true returns canonical JMAP UTC). ' + LIST_SENT_AT_DESC + ' ' + LOCATION_FIELDS_DESC + ' ' + PREVIEW_SIZE_DESC + ' ' + COMPACT_ATTACHMENT_DESC + ' query is optional: search_emails with no query returns recent mail matching only the structural filters (for a plain folder listing use list_emails). Results come newest first; sortBy orders them by sentAt, size, from, to or subject instead, e.g. sortBy:"size" for the largest messages first. limit default 20, max 100. ' + FIELDS_TOOL_DESC + ' ' + POSITION_TOOL_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            query: {
              type: 'string',
              description: 'Free-text terms matched across subject, body, and participants. Operator syntax like "from:"/"to:"/"subject:" (or boolean AND/OR) is matched literally, not parsed — use the dedicated from/to/cc/bcc/subject params for those. Optional.',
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
              description: lenientBool('Filter emails with attachments. This is the server\'s own hasAttachment property, compared directly (RFC 8621 §4.4.1) — the same heuristic value the results report, not a count of parts. It answers "is there content attached", so a message whose only image is a small embedded one (a signature logo) is filtered OUT by hasAttachment:true. There is no server-side filter for embedded images; to find those, fetch candidates with get_email and read the attachment entries.'),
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
              description: `Only emails received at or after this time. Accepts a date ("2026-07-20"), a full datetime ("2026-07-20T14:30:00Z", or with an offset such as "2026-07-20T14:30:00+01:00") or a relative date (below) - no other format, so no unpadded/slash-separated dates and no free text like "20 July 2026". A date-only value means midnight at the start of that day in the configured time zone (${CONFIGURED_TIMEZONE}; FASTMAIL_TIMEZONE, the zone the calendar tools and the rendered date use), so it includes the whole of that local day; a datetime with no Z and no offset is read in that zone too. ${RELATIVE_DATE_PARAM_DESC} An empty string is rejected; omit the parameter to search without a start bound.`,
            },
            before: {
              type: 'string',
              description: `Only emails received before this time (exclusive). Accepts a date ("2026-07-20"), a full datetime ("2026-07-20T14:30:00Z", or with an offset) or a relative date (below) - no other format, so no unpadded/slash-separated dates and no free text like "20 July 2026". A date-only value means midnight at the start of that day in the configured time zone (${CONFIGURED_TIMEZONE}; FASTMAIL_TIMEZONE, the zone the calendar tools and the rendered date use), so it excludes that whole local day; pass the following date to include it. A datetime with no Z and no offset is read in that zone too. ${RELATIVE_DATE_PARAM_DESC} An empty string is rejected; omit the parameter to search without an end bound.`,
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
            fields: fieldsSchemaProperty(),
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
              description: 'Postal addresses, as {full, label?} objects only. They REPLACE the stored set: nothing merges, and any field the stored entries carried is lost.' + LENIENT_OBJECT_LIST_DESC,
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
          'Delete a contact. IRREVERSIBLE: a contact does not go to Trash. Returns {deleted, deletedCard}: the id, and the card as it stood just before, which is the only copy left. ' +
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
          'List all calendars. ' +
          'A COLLECTION THE SERVER FAILED TO DESCRIBE IS NAMED RATHER THAN DROPPED: when an entry inside the account\'s calendar home comes back broken, it cannot appear as a row — the failure destroys its display name and its type together — so the response carries a trailing "Note:" line CONTAINING the phrase "' + BROKEN_COLLECTION_PHRASE + '", followed by its path and then by what that failure does and does not mean. The line OPENS "Note: a collection ' + BROKEN_COLLECTION_PHRASE + ': " for one and "Note: 3 collections ' + BROKEN_COLLECTION_PHRASE + ': " for several, and runs on well past there — so match on the phrase, never on a whole line and never on the singular subject. It is not known whether that collection was a calendar, and the note does not claim it was; treat the listing as the calendars that DID answer. A calendar list built while one was broken is NEVER cached, so the next calendar call re-asks the server. ' +
          'THE RESIDUAL, so it is not mistaken for a guarantee: a healthy list IS cached for the life of the process, so a calendar that breaks AFTER a successful discovery keeps being listed here until the server restarts. This detection runs when the list is built, not on every call.',
        inputSchema: {
          type: 'object',
          properties: {},
        },
      },
      {
        name: 'list_calendar_events',
        description:
          'List events from a calendar, one entry per occurrence in the requested window. ' +
          'RECURRING EVENTS ARE EXPANDED: give startDate/endDate and a repeating event returns one entry for each occurrence that falls inside the window, with start/end set to that occurrence\'s real dates — so a fortnightly event across three months is several entries, not one. Reading four recurrence fields tells you exactly what a date is: `recurrenceId` present means start/end ARE the in-window occurrence; `recurrenceRule` present (the RRULE, or `unparsedRecurrenceRule` when it cannot be read) means you are looking at the series master shown at its ORIGINAL start date, which may be years before the window; `recurrenceDates` present (the RDATE values, comma-separated) means the same thing for a series that LISTS its occurrences instead of stating a rule, so it too is a master at its original date; `isRecurring` says the entry belongs to a repeating series, and on any row read out of a VEVENT its ABSENCE says the entry does NOT repeat — the field is decided there, never left off for want of evidence. TWO KINDS OF ROW MAKE NO RECURRENCE CLAIM. One: a stored record this server can read no VEVENT out of still produces a row, titled "Untitled", marked `unreadable: true` and carrying no dates, with a trailing "Note:" line; `isRecurring` is absent on it because nothing about it was established rather than because it does not repeat. The other: a row marked `malformedStructure: true`, whose data is not well formed, so a missing `isRecurring`, or any other missing field, may be something this server could not read; a trailing "Note:" line says so. The listing checks the data it read for that row and the stored record it re-reads for every timed or single-block event (see below), so only an all-day series it does not re-read can be stored malformed and go unmarked here; get_calendar_event marks it. `recurrenceDates` READS EACH VALUE IN THE ZONE OF THE RDATE LINE IT CAME FROM, BUT THE JOINED LIST DOES NOT SAY WHICH: a value stored in a zone or in UTC is shown on the configured clock like `start`; a date stays a date; of a PERIOD, each date-time end is shown that way and a duration is kept; a floating value, and one in a zone this server cannot resolve, keeps its own clock. So a plain time in the list may be a configured-zone time, a floating clock or a clock in a zone that could not be resolved, and nothing in the list tells them apart. Read it as proof that other dates exist, not as a timetable — pass a window and let the server expand the series if you need real occurrence times. A SERIES THAT ONLY LISTS ITS DATES IS MATCHED BY THE WINDOW OVER ITS OWN START ALONE: where a series states no RRULE and lists its occurrences as RDATEs, Fastmail indexes it across `DTSTART` only, so a window covering one of those listed dates but NOT the series start returns nothing whatsoever for it — the row is ABSENT rather than mis-dated, nothing in the response marks the omission. Widen the window until it reaches the series start. Master and occurrence are the usual split, but the two fields CAN appear together — RFC 5545 allows an override block to carry its own rule — and where they do, `recurrenceId` names the instance this entry is and `recurrenceRule` is that block\'s own rule, not the series\'. ' + CALENDAR_RECURRENCE_RULE + ' In an expanded window the FIRST occurrence of a series arrives with no recurrenceId of its own (the server marks only instances after the first), so where the window holds that occurrence and no sibling, the entry the server sent is indistinguishable from a one-off. This tool settles those entries for you by re-reading their stored records, which still state the repeat, so `isRecurring` is trustworthy on every row it was read out of a VEVENT for, except one marked `malformedStructure` — and if that follow-up read cannot be completed, or comes back with no readable event in it, the whole call fails rather than return rows it cannot vouch for. ' +
          'EVERY OCCURRENCE OF A SERIES CARRIES THE SAME `id`, and that id names the SERIES, not the occurrence: seven rows of a fortnightly event are seven identical ids. update_calendar_event and respond_to_calendar_event REFUSE that id, and so does delete_calendar_event unless it is also given `occurrence`. To delete ONE occurrence, pass the series id to delete_calendar_event with `occurrence` set to the row\'s `recurrenceId` (the row without one is the series\' first occurrence, which is never deleted); see that tool for the series it refuses. Use the Fastmail web interface to change a repeating event. A row\'s `url` is the SAME record under another name and is EQUALLY SERIES-WIDE: it reaches the identical refusal, so it is not a way round it. Where the `url` IS the handle to reach for is the other case an id can be wrong: two calendars holding the SAME id, which those tools also refuse. A url with a record still at it ADDRESSES exactly one, so it is not the ambiguous case unless another record carries that url as its UID; a url whose record was deleted addresses nothing and is matched as a UID instead — see their `eventId` parameter. ' +
          'ROWS CARRY CORE FIELDS ONLY — never `participants` and never `organizer`, even on an event that has them, because this tool does not fetch them. An absent participant list here does NOT mean the event has no attendees, and empty fields are omitted throughout, so there is nothing to distinguish "none" from "not asked for". Call get_calendar_event on the id before any destructive call: it is the only way to see who a delete can mail. ' +
          'WITHOUT startDate/endDate THE NEXT MONTH IS LISTED: the window runs from the start of today in the configured timezone for 31 days, expanded like any other window, and the response says so in a trailing "Note:" line naming the range actually searched. There is no unwindowed listing. Pass a window to ask about other days; call get_calendar_event on an id to see the unexpanded series master. ' +
          'A DATE IS A LOCAL DAY: startDate/endDate written as plain dates (2026-08-12) cover that calendar day in the account\'s configured timezone (FASTMAIL_TIMEZONE, falling back to this server\'s own zone, or UTC when that is not a full IANA name — the same zone every email `date` is shown in), NOT the UTC day. A datetime with no Z and no offset is read as local time too. Only a value carrying Z or a numeric offset means the exact instant it names, so that is how to ask for something the local-day rule cannot express. Relative dates (today, 7d, +2w; see startDate) name a local day too. ' +
          'ONE-SIDED WINDOWS ARE BOUNDED: pass only startDate (or only endDate) and the missing half is filled in 31 days away. The response says so in a trailing "Note:" line naming the range actually searched; pass both bounds to choose the span yourself. ' +
          `ONE SERIES TOO DENSE FOR THE WINDOW FAILS THE WHOLE CALL: if any single repeating event expands to more than ${CALENDAR_MAX_OCCURRENCES_PER_SERIES} occurrences in the range searched, the call returns an error naming that event (title, id, occurrence count and calendar) instead of a listing, even though every other event was fine. Narrow the window so it covers fewer of that event's occurrences, or pass a calendarId that does not hold it. ` +
          'Every calendar the account listed is queried before the results are sorted and paged, so `limit` and `position` walk one earliest-first list across all of them (a collection the server failed to list is not in that set, and the response names it — see the discovery clause below). Results are ONE PAGE: the summary line always states the total number of matching events, and when more remain it carries a `nextPosition` to pass back as `position`. No `nextPosition` means you have seen every match. Each page is a fresh read of every calendar in the window, so it costs a full read, and a change to the calendar between calls can move rows across a page boundary. ' +
          `${CALENDAR_READ_TIMES} The calendar server hands expanded occurrences back as UTC instants with the event's own zone stripped, so this tool re-reads each timed event's stored record (in the same follow-up read as above) to recover \`native\` and \`floating\` for every row, an edited occurrence taking its own zone. Two differences from get_calendar_event, both the calendar server's conversion: an end stored floating beside a start in a zone is read on the start's zone, with no \`endFloating\`; and a stored zone this server cannot resolve is named as \`native: { timeZone }\` with no clock, the times being the calendar server's own conversion of it, so no \`unresolvedTimeZone\` appears on a listed row. ` +
          '`transparency` APPEARS ONLY WHEN THE EVENT DOES NOT BLOCK YOUR CALENDAR. A row carrying `transparency: "free"` is an event you are still available during — typically an all-day marker. A ROW THAT SAYS NOTHING IS BUSY: most events are, so the field is omitted on them to keep rows small, and its absence here is never "unknown" - except on a row marked `unreadable`, whose busy state was never read and is unknown, and on a row marked `malformedStructure`, whose busy state may not have been read. For any other row, call get_calendar_event, which states the value on every event, if you want it said out loud (it may not be able to open an `unreadable` row: given its url it answers if the record now comes back whole, and otherwise reports a record it could not use as an event). A value that is neither "busy" nor "free" is the stored iCalendar token reported verbatim, which means the record holds something outside the two the spec defines. ' +
          'WHICH ROWS MAY SIT OUTSIDE THE WINDOW. Rows are filtered EXACTLY against the window you asked for, and all-day events are your account\'s LOCAL days: a date-only value covers that whole day in the configured zone, and an all-day event on a neighbouring day is not returned. ONE KIND OF ROW CAN STILL SIT OUTSIDE IT: a block that still carries its own recurrence (`recurrenceRule`, `unparsedRecurrenceRule` or `recurrenceDates`) is never dropped whatever its dates say — its start is the series\' ORIGINAL date, which may be years away, and judging it on that would delete a real event rather than misdate it. It only ever ADDS a row, so check each `start` against the window you asked for rather than assuming every row is inside it. A FLOATING timed event is judged on its own clock read in the configured zone, the clock it is shown at. A SECOND CASE IS NOT A ROW SITTING OUTSIDE THE WINDOW BUT A ROW THAT NEVER ARRIVES: the RDATE-only series described above. So an empty result is NOT proof of a free day on ANY account, and a "nothing on then" answer built from this call alone can be wrong in the direction that matters. ' +
          'A TOTAL calendar-discovery failure is reported as an error, never as an empty list, and a calendarId matching no calendar is an error too — never an empty result. An empty or whitespace-only calendarId is that same error, not "every calendar". A calendarId whose display NAME matches more than one calendar is an error as well, naming each match with its URL: WHEN A calendarId IS GIVEN this call reads that one calendar or none, never a union of the calendars sharing a name. (Omitting calendarId still reads every calendar — that is the one case where more than one is read, and it is not ambiguous because nothing was named.) ' +
          'A PARTIAL failure has THREE distinct forms and they behave differently. (1) A collection that comes back BROKEN INSIDE THE CALENDAR-HOME LISTING is detected when that list is built: this call answers from the calendars that did list and adds a trailing "Note:" line whose subject ends "' + BROKEN_COLLECTION_PHRASE + '" (the subject counts them: "a collection …", or "N collections …"; the line itself continues past the path) naming its path. The failure destroys the collection\'s name and type, so nothing can say whether it was a calendar — but if it was, its events are missing from these results AND from the total, so an empty or quiet answer is not proof of a free day. A list built while one was broken is never cached, so the next call re-asks. (2) A calendar that LISTED and then fails when its events are read fails this WHOLE call with an error — there is no "rest of it" to answer from, so no partial result is returned. That includes an answer with a success status whose body does not parse, is cut short, or is not sent as XML: it is an error, never read as an empty calendar. (3) A collection this account cannot see at all is invisible: the server omits it from the listing entirely, leaving no trace for anything here to report.',
        inputSchema: {
          type: 'object',
          properties: {
            calendarId: {
              type: 'string',
              description: `Which calendar to read (optional; OMIT it to read every calendar — an empty string is NOT a way to ask for all of them). ${CALENDAR_ID_MATCHING_DESC}`,
            },
            startDate: {
              type: 'string',
              description:
                'Start of the window, inclusive. Either a date (2027-03-01, meaning midnight LOCAL time at the start of that day — see the local-day rule in this tool\'s description) or a full datetime (2027-03-01T09:00:00Z or 2027-03-01T09:00:00+10:00, each taken exactly as written; 2027-03-01T09:00:00 with no designator is read as local time). The seconds may be left out (2027-03-01T09:00Z) or carry a fraction, which is dropped; the Z may be lowercase; an offset may drop its colon (+1000). A RELATIVE DATE is read as the local date it names: today, yesterday, tomorrow, or a whole number up to 9999 then d, w, m or y (7d, 2w, 3m, 1y) counted BACK from today in the configured zone; a leading + counts ahead (+7d), a leading - is the same as none, months and years step the calendar and clamp to the month\'s last day, and a trailing "Note:" line gives the instant each one resolved to (for endDate, the date and then its exclusive end). Other spellings such as 2027/03/01, "March 1 2027" or "7 d" are rejected rather than guessed at, and so is a day its month does not have (2027-02-30) — which would otherwise roll silently into the next month and move the window. THE PAIR IS VALIDATED: if both bounds are given and startDate does not resolve strictly before endDate the call is rejected, and two bounds resolving to the same instant are rejected as a zero-length window rather than answered with nothing.',
            },
            endDate: {
              type: 'string',
              description:
                'End of the window, exclusive. Same accepted spellings and the same local-day rule as startDate, with one difference: a DATE-ONLY endDate covers the WHOLE of that day (2027-03-10 runs through to local midnight at the start of the 11th), so a single-day query is startDate and endDate on the same date. A datetime — with a designator or without — is taken literally as the exclusive end, with no day added. This deliberately differs from create_calendar_event\'s `end`, where a date-only value is exclusive at the START of that day (RFC 5545 DTEND): there the value names one edge of a single event, here it names the last day you are asking about, and reading it as the start of that day would make a one-day query a zero-length window that returns nothing. The pair is validated the same way startDate describes: a backwards or zero-length window is rejected, naming both values and the range they resolved to.',
            },
            limit: {
              type: ['number', 'string'],
              description: 'Maximum number of events to return (default: 50, max: 100). A larger value is reduced to 100; read past it with `position`. The summary line states the total of rows that MATCHED, so a total above the number returned means more pages remain.',
              default: 50,
            },
            position: {
              type: ['number', 'string'],
              description: 'Skip this many events before returning the page: a 0-based offset into the full sorted list (every calendar queried, earliest start first), and the way to read past `limit` (e.g. limit:50, then position:50, position:100). Take the value from the previous response\'s `nextPosition` rather than computing it; it is absent once the last page has been returned. Omit it, or pass 0, for the first page. A position past the end is not an error: it returns an empty page alongside the real total. EVERY PAGE RE-READS EVERY CALENDAR in the window, so each page costs a full read, and an event added, moved or deleted between calls can shift rows across a page boundary, repeating or skipping one. Events sharing a start time always come back in the same order, so an unchanged calendar pages without overlap or gap. Must be a whole number, 0 or greater: a negative value or a fraction is rejected.',
            },
          },
        },
      },
      {
        name: 'get_calendar_event',
        description:
          'Get a specific calendar event by ID. Unlike list_calendar_events this returns `organizer` and `participants` when the event has them, so it is the call to make before deleting or rescheduling anything: it is the only way to see who the server can mail: a participant shown `silent: true` is not mailed, and the write tools\' `notify` says when the rest are. An event marked `malformedStructure: true` has data that is not well formed, so even here the details shown for it may be incomplete; a trailing "Note:" line says so. ' +
          'For a repeating event this returns the SERIES MASTER: `isRecurring` is set, and start/end are the series\' original dates, NOT the next or nearest occurrence. What states the repeat is `recurrenceRule` (the RRULE, or `unparsedRecurrenceRule` when it cannot be read) or `recurrenceDates` (the RDATE values, comma-separated, for a series that LISTS its occurrences rather than stating a rule) — either or both may be present, and this is the path where they show up, because the master is returned unexpanded. ' + CALENDAR_RECURRENCE_RULE + ' `recurrenceDates` READS EACH VALUE IN THE ZONE OF THE RDATE LINE IT CAME FROM, BUT THE JOINED LIST DOES NOT SAY WHICH: a value stored in a zone or in UTC is shown on the configured clock like `start`; a date stays a date; of a PERIOD, each date-time end is shown that way and a duration is kept; a floating value, and one in a zone this server cannot resolve, keeps its own clock. So a plain time in the list may be a configured-zone time, a floating clock or a clock in a zone that could not be resolved, and nothing in the list tells them apart. It is proof that other dates exist, not a timetable. To find out when the event actually falls on given days, call list_calendar_events with a startDate/endDate window, which expands the recurrence. THAT ROUTE DOES NOT WORK FOR AN RDATE-ONLY SERIES: Fastmail\'s window filter matches such a record over its `DTSTART` alone, so a window covering one of the `recurrenceDates` values but not the series start returns NOTHING for it — the row never arrives and nothing marks its absence. Widen the window until it reaches the series start (the `start` in this response). The id is the series id. update_calendar_event and respond_to_calendar_event REFUSE a repeating event outright, and delete_calendar_event refuses the whole series but can delete ONE occurrence of it, given `occurrence`; change a series in the Fastmail web interface. One exception: where a record holds only overridden instances and no master at all, what comes back is one of those overrides and carries a `recurrenceId` — so a `recurrenceId` here means you are NOT looking at the series master. ' +
          `${CALENDAR_READ_TIMES} This path reads the stored record unexpanded, so it is where \`native\`, \`floating\` and the unresolved-zone fields show up; the rule is the same as list_calendar_events'.` +
          ' `transparency` IS ALWAYS PRESENT HERE, and it says whether the event blocks the account\'s free/busy: "busy" or "free". Unlike list_calendar_events, which carries it only when the event does not block your calendar, this call states it on every event — so you never have to read an absence. BUT READ WHERE THE VALUE CAME FROM: an event whose record says nothing about free/busy is reported as "busy", DERIVED from RFC 5545 §3.8.2.7 (an absent TRANSP property means OPAQUE) rather than read off the record. The event is busy either way. A stored iCalendar token that is neither of the spec\'s two values is reported verbatim, so a `transparency` that is neither "busy" nor "free" is what the record holds.' +
          ' A COLLECTION THAT COULD NOT BE SEARCHED IS NAMED: this call looks in every calendar the account listed, so when one collection came back broken in that listing, the response carries a trailing "Note:" line whose subject ends "' + BROKEN_COLLECTION_PHRASE + '" (the subject counts them: "a collection …", or "N collections …"; the line itself continues past the path) giving its path — and a "Calendar event not found" error carries the same fact, because the id you gave may name an event sitting in the collection nobody could read. See list_calendars for what that note can and cannot claim.' +
          ' A calendar that answers the lookup with a success status but a body that does not parse, is cut short, or is not sent as XML fails the call with an error saying so, never "Calendar event not found".' +
          ' A RECORD THE ID MATCHED THAT THIS SERVER COULD NOT USE AS THIS EVENT IS NAMED, NOT HIDDEN, unless it holds a different UID: one that came back missing its event data, an event, its `url` or its entity tag, or holding no event. Beside an event it could use, this returns that event and adds an `unreadableCopies` array naming each such record\'s calendar and `url` (no `url` where the server answered with an address outside that calendar), with a trailing "Note:" line; update_calendar_event, delete_calendar_event and respond_to_calendar_event refuse the id while any is there. With no event it could use, the call fails with an error naming them, not "Calendar event not found".' +
          ' AN ID NAMING TWO RECORDS IS ANSWERED HERE, NOT REFUSED: where two calendars hold the same id, this returns the FIRST copy, adds an `otherCopies` array to the JSON naming each other copy\'s calendar and `url`, and carries a trailing "Note:" line stating how many records the id names and that update_calendar_event, delete_calendar_event and respond_to_calendar_event will refuse it. Pass that `url` as eventId to read or write that copy alone. PASSING A `url` CHANGES WHICH COPY COMES FIRST, not merely how many are found: the record AT that url leads. The write tools act on it only where no other record carries that url as its UID: where one does, list_calendar_events shows that record\'s id as this url, so they refuse and name the addressed record\'s own UID as the id that reaches it, or say that no id reaches it alone; the "Note:" says which. That depends on the record still BEING there: a url whose event has been deleted addresses nothing and is matched as a UID like any other id, which can be ambiguous again.',
        inputSchema: {
          type: 'object',
          properties: {
            eventId: {
              type: 'string',
              description: 'ID of the event to retrieve.' + CALENDAR_EVENT_ID_DESC,
            },
          },
          required: ['eventId'],
        },
      },
      {
        name: 'create_calendar_event',
        description: `Create a new calendar event. Supports date-only (e.g. 2026-04-01) for all-day events. DTEND is exclusive per RFC 5545 — a one-day event on April 1 needs end: 2026-04-02. AN ALL-DAY EVENT IS CREATED FREE, A TIMED EVENT BUSY, unless you say otherwise. With \`transparency\` omitted, a date-only start/end marks the day without blocking your free/busy, and a timed event blocks its hours; both defaults match what the Fastmail client itself does. Pass \`transparency\` to override either one — "busy" on an all-day event to block the whole day, "free" on a timed one to stay showing as available. A date-only start goes with a date-only end; a date-only value beside a timed one is rejected, and so is an end that is not later than start. A timed value with no Z or offset is a wall clock READ IN THE CONFIGURED ZONE, or in \`timeZone\`; one with Z or an offset names its own instant. Both land in ONE zone: the event is written on that zone's clock with its name, a Z/offset value converted to the same instant there, so a plain start and a Z end may be mixed. This tool takes no per-value zone, so an event whose two ends sit in different named zones cannot be made with it. Such an event is legal and does exist (a flight departing one zone and landing in another). A wall clock the zone skips when daylight saving starts is moved forward by the gap (02:30 in Australia/Sydney on the morning clocks go forward is written as 03:30); one the zone repeats when daylight saving ends is read as its first pass. A Z/offset value whose instant falls in the second pass has no clock of its own in that zone: when both values carry Z or an offset, both are written in UTC, and beside a wall clock it is rejected. Write both as strict ISO-8601 (2026-04-07, 2026-04-07T14:00:00, 2026-04-07T14:00:00Z, or 2026-04-07T14:00:00+10:00): other spellings such as 2026/04/07 or "April 7 2026" are rejected rather than guessed at, and so is a day that does not exist in its month (2026-02-31) or a time outside years 0001-9999 on the clock of the zone it is written in. ` +
          `A PLAIN TIME IS READ IN THE CONFIGURED ZONE (${CONFIGURED_TIMEZONE}) UNLESS YOU PASS \`timeZone\`, and this tool never asks you to compute an offset. \`timeZone\` only QUALIFIES a designator-less start/end — a bare wall clock with no Z and no date-only marker — because that is the one shape with no zone of its own to contradict. Pass \`timeZone\` as an IANA name (e.g. "Australia/Sydney") to read that wall clock in it and write the event there; OMITTING it does NOT mean floating here. Combining \`timeZone\` with a start/end that already carries Z/an offset, or with a date-only value, is rejected — both already name their own instant or have no time component, so \`timeZone\` would contradict rather than qualify. \`timeZone: null\` and an empty/whitespace string are rejected too: there is no way to force a genuinely floating write through this parameter. The response gives the stored start and end as get_calendar_event shows them, on the configured zone's clock, each followed by where it was written: a zone name (and the clock written there, where that zone is not the configured one), UTC, or all-day (no time component). ` +
          `PARTICIPANTS ARE NOT EMAILED UNLESS YOU PASS notify: true: by default each is written silent, so the server sends them no invitation, and no update or cancellation later either. participants entries may be { email, name? } objects or bare email-address strings. Text size limits: title, description, location and each participant name/email are capped at ${MAX_ICAL_FIELD_KB}KB each, at most ${MAX_ICAL_PARTICIPANTS} participants, and all of that text together must stay under ${MAX_ICAL_TOTAL_KB}KB. Oversized input is rejected naming the field and the limit — nothing is silently truncated. ` +
          'A COLLECTION THAT FAILED TO LIST IS NEVER A TARGET: when an entry in the account\'s calendar home came back broken, it has no name and no id to write to, so naming it here is refused with "Calendar not found" — the refusal lists the calendars that DID answer and gives the broken collection\'s path, because a destroyed name is indistinguishable from a typo. Writing to a healthy calendar succeeds as normal and the response carries a trailing "Note:" line whose subject ends "' + BROKEN_COLLECTION_PHRASE + '" (the subject counts them: "a collection …", or "N collections …"; the line itself continues past the path) naming what could not be seen. Nothing in that collection was read or written; no copy of the event was looked for there, because a create looks for none anywhere. See list_calendars.',
        inputSchema: {
          type: 'object',
          properties: {
            calendarId: {
              type: 'string',
              description: `Which calendar to create the event in (required). ${CALENDAR_ID_MATCHING_DESC}`,
            },
            title: {
              type: 'string',
              description: `Event title (max ${MAX_ICAL_FIELD_KB}KB). Surrounding whitespace is trimmed, and a whitespace-only title is rejected, as on update_calendar_event.`,
            },
            description: {
              type: 'string',
              description: `Event description (optional, max ${MAX_ICAL_FIELD_KB}KB). Surrounding whitespace is trimmed, and an empty or whitespace-only description is rejected, as on update_calendar_event.`,
            },
            start: {
              type: 'string',
              description: 'Start time in ISO 8601 format or date-only for all-day events (e.g. 2026-04-07). A time with no Z or offset (2026-04-07T14:00:00) is read in the configured zone, or in timeZone; ...Z or ...+HH:MM names its own instant. Date-only exactly when end is. Only these spellings are accepted — 2026-04-07, 2026-04-07T14:00:00, ...Z, or ...+HH:MM (or ...+HHMM) — and the date must be a real day in its month and the time a real time of day: hours 00-23, so 24:00:00 is rejected (pass 00:00:00 on the next day).',
            },
            end: {
              type: 'string',
              description: 'End time in ISO 8601 format, read as start is, date-only exactly when start is, and later than start. Same accepted spellings as start. For all-day events, DTEND is exclusive — a one-day event on April 1 requires end: 2026-04-02',
            },
            location: {
              type: 'string',
              description: `Event location (optional, max ${MAX_ICAL_FIELD_KB}KB). Surrounding whitespace is trimmed, and an empty or whitespace-only location is rejected, as on update_calendar_event.`,
            },
            transparency: {
              type: 'string',
              enum: [...TRANSPARENCY_VALUES],
              description: 'Whether this event blocks the account\'s free/busy: "busy" or "free". Optional. Omit to take the default, which follows the event\'s frame the way the Fastmail client does — an all-day event is created free, a timed event busy. Passing a value overrides that on either frame and records the choice on the event, so "busy" on an all-day event blocks the whole day and "free" on a timed one leaves you showing as available.',
            },
            timeZone: {
              // 'null' stays a valid schema type: it is a real input with its own tailored
              // rejection, which a validating client would otherwise pre-empt with a generic
              // schema-mismatch error.
              type: ['string', 'null'],
              description: `IANA zone name (e.g. "Australia/Sydney") for a designator-less start/end — the ONE shape it can qualify: the wall clock is read in it and the event is written in it. Omit to read and write in the account's configured zone (${CONFIGURED_TIMEZONE}); this is create's default and is never floating. MUST contain a region-qualifying slash, or be "UTC" in any case — a bare abbreviation or alias such as "EST", "NZ", "GMT" or "Zulu" is REJECTED even though it resolves to a real zone, because it is ambiguous: "EST" resolves to a fixed-offset zone with no daylight saving, NOT US Eastern. Write "Pacific/Auckland" rather than "NZ". An Etc/GMT name (e.g. "Etc/GMT+10") is accepted, but it carries the POSIX sign, the INVERSE of its offset: "Etc/GMT+10" is UTC-10:00, and "Etc/GMT-10" is UTC+10:00. The write confirmation states the real offset beside it. Written as its CANONICAL IANA spelling, which may differ in case or alias from what you passed (e.g. "us/pacific" is written as "America/Los_Angeles"). Rejected: combined with a start/end that already carries Z/an offset or is date-only (both already name themselves), and \`null\`/empty/whitespace (there is no way to force a floating write here — this server never creates a floating calendar time). A zoned start/end is always written with a VTIMEZONE definition per zone referenced (RFC 5545 §3.6.5), generated from the runtime's own timezone data. Generating that definition is bounded: an event spanning more than a century, an event starting before year 2 (and, depending on its time zone, one in the first days of year 2 too), or an event ending in year 10000 or later (UTC) — which, depending on its time zone, includes one ending late on 31 December 9999 — is rejected rather than accepted, with the thrown error stating the exact bound.`,
            },
            participants: participantsSchemaProperty(
              `Event participants (optional, at most ${MAX_ICAL_PARTICIPANTS}). Automatically adds ORGANIZER from CalDAV username.`,
              'Without notify: true, each attendee is written silent and is not emailed, now or by a later update or delete.',
            ),
            notify: {
              type: ['boolean', 'string'],
              description: lenientBool('Whether the participants are emailed an invitation. Default false: each attendee is written with SCHEDULE-AGENT=NONE, so the server mails them nothing now and nothing on any later update or delete, until update_calendar_event with notify: true invites them; get_calendar_event shows such an attendee as `silent: true`. true writes ordinary attendees, whom the server invites as soon as the event is written. Ignored without participants. The response says which was asked of the server; it cannot say whether mail went'),
            },
          },
          required: ['calendarId', 'title', 'start', 'end'],
        },
      },
      {
        name: 'update_calendar_event',
        description: `Update an existing calendar event. AN AMBIGUOUS ID IS REFUSED: where two calendars hold the same id this patches neither, and names every copy with its calendar and its \`url\` so you can pass the one you mean — see the \`eventId\` parameter. So is an id matched to a record that did not come back whole (see eventId): nothing is patched, and the refusal names that record. SINGLE (NON-REPEATING) EVENTS ONLY: a repeating event is REFUSED, and no parameter overrides that — eventId names the whole series (every occurrence row list_calendar_events returns for a repeating event carries the same id, and so does its url), a patch would move EVERY occurrence past and future, and this server cannot create a repeating event, so it will not rewrite one it has no way to put back. Change a repeating event, or one occurrence of it, in the Fastmail web interface instead; get_calendar_event still reads it here. An event stored with an event nested inside another component is refused too, since that layout can hide a repeat rule or an attendee from these checks. REPEATING covers a series that LISTS its occurrences (an RDATE series, the one that shows \`recurrenceDates\` and no \`recurrenceRule\` or \`unparsedRecurrenceRule\`) exactly as much as one stating a rule, and a record made only of edited occurrences. Preserves all existing data (attendees, reminders, recurrence rules, etc.) not being changed. Omit a field to leave it unchanged; passing an empty/whitespace string for title, description, or location is rejected (use clearFields to delete description, location or transparency). A NEW TIME IS WRITTEN IN THE EVENT'S OWN ZONE. A wall clock with no Z or offset is read in the configured zone (or in \`timeZone\`), a Z/offset value names its own instant, and either is written as that instant on the clock of the zone the event's start or end is stored in: an event stored at 09:00 Pacific/Auckland, moved to "06:00" on an Australia/Sydney account, is written as 08:00 Pacific/Auckland. A value passed for a side stored in UTC is written in the configured zone, under its name, or in the named zone the side left alone is stored in (refused if this server cannot resolve that zone); a UTC side left alone is rewritten to the same instant on the clock the passed side was written on, so the pair keeps one form and one zone, and where that instant falls in that zone's repeated hour on its second pass, both stay in UTC. On an event stored floating (no zone), a wall clock stays floating, and a Z/offset value is written in the configured zone. A stored time whose zone this server cannot resolve, such as a vendor name like "AUS Eastern Standard Time", cannot be written into: that update is refused, and passing both start and end with \`timeZone\`, or both date-only, goes through. A wall clock the zone skips when daylight saving starts is moved forward by the gap; one it repeats when daylight saving ends is read as its first pass; a Z/offset value in the second pass has no clock there, and is written in UTC only when both values end up in UTC, otherwise refused. A new start/end is checked against the value it will sit beside — the other one you passed, or the stored one you left alone: they must end up in the same form (both date-only, both UTC, both floating, or both in a named zone) and end must be later than start, otherwise the update is rejected. When both values end up carrying DIFFERENT named time zones — a flight departing one zone and landing in another is a legal event whose wall clocks read backwards — their order is judged on INSTANTS rather than on the wall clocks: Rome 10:00 to New York 08:00 the same day is written, New York 07:00 to Rome 08:00 is rejected. The check stands down only where a time zone name cannot be resolved at all, such as a vendor name like "AUS Eastern Standard Time". An event stored with a DURATION instead of an end keeps it when only start changes, and a date-only start is then refused beside a DURATION with a time part (PT1H); pass end as well, which replaces the DURATION. So moving an event to a different day means passing BOTH start and end. Both are read as strict ISO-8601, matching create_calendar_event: a non-ISO spelling like 2026/04/07, or a day its month does not have (2026-02-31), is rejected rather than guessed at, and so is a time outside years 0001-9999 on the clock of the zone it is written in. FREE/BUSY IS ONLY EVER CHANGED WHEN YOU ASK: pass \`transparency\` ("busy" or "free") to set or replace it, or \`clearFields: ["transparency"]\` to delete the property (the event still reads as busy — that is what an event saying nothing means — it just no longer says so). Omit both and the stored value is left exactly as it is, no matter what else this call changes. In particular, changing an event between all-day and timed hours does NOT touch its free/busy in either direction: an all-day event you convert to a meeting stays marked free until you say otherwise, and a timed event you convert to all-day keeps whatever it had. Pass \`transparency\` in the same call as the new dates when a converted event should read differently; create_calendar_event is the only tool here that picks a default. ` +
          `\`timeZone\` only QUALIFIES a designator-less start/end you are ALSO passing in this same call — the one shape with no zone of its own to contradict. With BOTH start and end it re-zones the event: both are read in that zone and written in it. With only ONE it says how to read that value, nothing more: the value is still written in the event's own zone, so on an event stored at 09:00 Pacific/Auckland, "06:00" with \`timeZone: "Pacific/Auckland"\` is written as 06:00 there, and on a floating event the value is written floating as the configured zone's clock of that instant. Rejected: \`timeZone\` combined with a start/end that already carries Z/an offset or is date-only (both already name themselves); \`timeZone\` with NEITHER start nor end (to re-zone, pass both start and end alongside it, as that zone's clock times: what a read shows is on the configured clock, so re-sending it unchanged would move the event); and \`null\`/empty/whitespace (there is no way to force a floating write through this parameter). For each side actually written this call, the response gives it as get_calendar_event shows it, on the configured zone's clock, followed by where it was written: a zone name (and the clock written there, where that zone is not the configured one), UTC, floating (no zone), or all-day (no time component). ` +
          `MAIL FOLLOWS \`notify\`; see that parameter. WARNING: providing participants replaces the attendee list and each attendee's data (acceptance status, roles, etc.), except that an attendee who stays keeps whether they are silent. participants: [] removes all attendees, and its entries may be { email, name? } objects or bare email-address strings. Text size limits match create_calendar_event: title, description, location and each participant name/email are capped at ${MAX_ICAL_FIELD_KB}KB each, at most ${MAX_ICAL_PARTICIPANTS} participants, and all of that text together must stay under ${MAX_ICAL_TOTAL_KB}KB. Oversized input is rejected naming the field and the limit — nothing is silently truncated. ` +
          'A COLLECTION THAT FAILED TO LIST DOES NOT BLOCK THE UPDATE: when an entry in the account\'s calendar home came back broken, this call still patches the copy it found in a collection that did answer, and the response carries a trailing "Note:" line whose subject ends "' + BROKEN_COLLECTION_PHRASE + '" (the subject counts them: "a collection …", or "N collections …"; the line itself continues past the path) naming what it could not look in. Nothing is left half-done — the event is searched for once and written once — but where the SAME UID also exists in the collection that failed, that copy is not patched. A "Calendar event not found" error carries the same path, since the id may name an event in the collection nobody could read.',
        inputSchema: {
          type: 'object',
          properties: {
            eventId: {
              type: 'string',
              description: 'ID of the event to update, or equivalently the `url` from a list_calendar_events row — both resolve to the same record and both are refused when it repeats. An id taken from an occurrence row of a repeating event is the SERIES id, which is why this tool refuses it.' + CALENDAR_EVENT_ID_DESC,
            },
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
              description: 'New start time in ISO 8601 format (2026-04-07, 2026-04-07T14:00:00, ...Z, or ...+HH:MM or ...+HHMM; the date must be a real day in its month and the time a real time of day, hours 00-23, so 24:00:00 is rejected). A time with no Z/offset is read in the configured zone, or in timeZone; either kind is written in the zone the event is stored in, and on a floating event a time with no Z/offset stays floating. Must end up in the same form as the end it sits beside (the one you pass, or the stored one) and before it — pass both start and end when moving the event.',
            },
            end: {
              type: 'string',
              description: 'New end time in ISO 8601 format, in the same form as the start it sits beside and later than it. Same accepted spellings as start. DTEND is exclusive per RFC 5545',
            },
            location: {
              type: 'string',
              description: `New event location (max ${MAX_ICAL_FIELD_KB}KB)`,
            },
            transparency: {
              type: 'string',
              enum: [...TRANSPARENCY_VALUES],
              description: 'Whether this event blocks the account\'s free/busy: "busy" or "free". Sets or replaces the stored value; omit to leave it alone. Cannot be combined with `transparency` in clearFields — pass it as a value or clear it, not both. This is the ONLY way an update changes an event\'s free/busy — nothing else this tool does touches it, including converting the event between all-day and timed hours.',
            },
            timeZone: {
              // 'null' stays a valid schema type, as on create_calendar_event.
              type: ['string', 'null'],
              description: 'IANA zone name (e.g. "Australia/Sydney") for a designator-less start/end you are ALSO passing this call — the ONE shape it can qualify. With BOTH start and end, the event is re-zoned into it; with only one, it says only how to read that value, which is still written in the event\'s own zone. Omitted, a value with no Z/offset is read in the configured zone, and on an event whose stored time is floating it stays floating. A stored start/end line that is malformed (a misplaced quote in its parameters, whitespace beside a parameter name, no value, or a control character in its TZID), or that names a zone this server cannot resolve, REFUSES an update that would write into it: pass both start and end with timeZone, or both date-only. MUST contain a region-qualifying slash, or be "UTC" in any case — a bare abbreviation or alias such as "EST", "NZ", "GMT" or "Zulu" is REJECTED even though it resolves to a real zone, because it is ambiguous: "EST" resolves to a fixed-offset zone with no daylight saving, NOT US Eastern. Write "Pacific/Auckland" rather than "NZ". An Etc/GMT name (e.g. "Etc/GMT+10") is accepted, but it carries the POSIX sign, the INVERSE of its offset: "Etc/GMT+10" is UTC-10:00, and "Etc/GMT-10" is UTC+10:00. The write confirmation states the real offset beside it. Written as its CANONICAL IANA spelling, which may differ in case or alias from what you passed (e.g. "us/pacific" is written as "America/Los_Angeles"). Rejected: with neither start nor end (to re-zone, pass both as that zone\'s clock times); combined with a start/end already carrying Z/an offset or date-only; and `null`/empty/whitespace. A zoned start/end carries a VTIMEZONE definition per zone referenced (RFC 5545 §3.6.5), recomputed from the runtime\'s own timezone data whenever start or end changes; a call that changes neither leaves the stored block(s) exactly as they were. Recomputing it is bounded: a resulting span longer than a century, a start before year 2 (and, depending on its time zone, one in the first days of year 2 too), or an end in year 10000 or later (UTC) — which, depending on its time zone, includes one ending late on 31 December 9999 — is rejected rather than accepted, with the thrown error stating the exact bound.',
            },
            participants: participantsSchemaProperty(
              `Replaces ALL existing attendees (at most ${MAX_ICAL_PARTICIPANTS}). Empty array removes all attendees. Omit to preserve existing attendees.`,
              'An attendee who stays keeps whether they are silent; a new one is written silent when notify is off for this call and ordinary when it is on, and notify: true makes every attendee ordinary. A removed attendee who was not silent is sent a cancellation only when notify is on. Omitting participants does not stop mail on an update; notify does.',
            ),
            notify: {
              type: ['boolean', 'string'],
              description: lenientBool('Whether the server\'s scheduling mail runs for this change: invitations, updates and cancellations to the attendees of an event you organise, or your reply to the organizer of an invitation you received. Omitted, it is on only when the event has not ended (judged on the end this change leaves) and, for an event you organise, at least one attendee is mailed, that is, not shown `silent: true` by get_calendar_event; for an invitation you received it is on until the event ends. It is off for an event with no organizer, whose attendees were never mailed, and for participants: [], which removes the organizer, so the server mails no one (measured). Even on, the server may send nothing for an event that ended long ago. false suppresses this one write\'s mail (a Scheduling-Enabled: F request header) and marks nothing on the event. true on an event you organise also clears the silent mark from every attendee, which invites them; passed alone, that is an update in itself, and notify alone is otherwise rejected as changing nothing. The response says what was asked of the server and why; it cannot say whether mail went'),
            },
            clearFields: {
              type: ['array', 'string'],
              items: { type: 'string', enum: ['description', 'location', 'transparency'] },
              description: 'Property names to delete from the event. Allowed: description, location, transparency. Cannot also pass the same field as a value. Clearing transparency deletes the event\'s statement about free/busy. The event still reads as busy — that is what an event saying nothing means — so this changes the record rather than the state: it is how you put an event back to the shape the Fastmail client writes for an ordinary busy event, which carries no such property at all. To mark an event busy in so many words, pass transparency: "busy" instead. A value that cannot be read as a list (a number, an object), or a non-string or blank entry, is rejected rather than ignored.' + LENIENT_LIST_DESC,
            },
          },
          required: ['eventId'],
        },
      },
      {
        name: 'delete_calendar_event',
        description:
          'Delete a calendar event by ID.' +
          ' AN AMBIGUOUS ID IS REFUSED: where two calendars hold the same id this destroys neither, and names every copy with its calendar and its `url` so you can pass the one you mean — see the `eventId` parameter. So is an id matched to a record that did not come back whole (see eventId): nothing is destroyed, and the refusal names that record.' +
          ' A WHOLE REPEATING EVENT IS REFUSED, and no parameter overrides that. So is deleting an event stored with an event nested inside another component, a layout that can hide a repeat rule or an attendee. eventId names the calendar record, and every occurrence row list_calendar_events returns for a repeating event carries that same id — so deleting by the id alone would destroy the entire series, every past and future occurrence with it, and mail every attendee a cancellation. This server cannot create a repeating event, so it will not destroy one it has no way to put back. REPEATING covers a series that LISTS its occurrences (an RDATE series, the one that shows `recurrenceDates` and no `recurrenceRule` or `unparsedRecurrenceRule`) exactly as much as one stating a rule, and a record made only of edited occurrences.' +
          ' ONE OCCURRENCE of a repeating event is deleted by passing `occurrence` with the series id: see that parameter for which value to pass and which series it refuses. The series gains one exclusion (an EXDATE in the series\' own time frame, which for a zoned series is the form the Fastmail client writes when you delete one occurrence); besides that, DTSTAMP and LAST-MODIFIED are set (inserted if absent), the master event swaps places with the first event block if an edited occurrence was stored first, and line endings are made uniform. SEQUENCE and every other line keep their content, so the series and every other occurrence survive. It sends no mail: a series with attendees or an organizer is refused. An occurrence edited on its own in the calendar is refused too, so the occurrence removed always carries the series\' own content. The calendar server is asked to confirm the occurrence exists before the write and is gone after it. If the write lands but the occurrence is not shown gone, the call still returns, and its first line says so instead of reporting a deletion: NOT REMOVED when the server still lists the occurrence (the exclusion may then have removed a different one), NOT CONFIRMED when the read after the write failed or its answer could not show the occurrence gone; either way the series carries the exclusion. The response echoes the whole stored record as it was before the write, raw, as `previousICalendar`, so what the write took away stays visible. create_calendar_event can make the occurrence again as a single event from it: the start is the excluded value, and the title, end (from the series\' duration), description and location can be read from previousICalendar; alarms, X- properties, SEQUENCE and anything else create_calendar_event has no parameter for are not carried, and the new event is not part of the series. That makes the write legible, not undoable: no tool here removes an exclusion, so the occurrence cannot be put back INTO the series.' +
          ' CAN SEND MAIL, as `notify` says: deleting an event you organise asks the server to email its attendees a cancellation from this account, and deleting an invitation you received (its `organizer` is someone else) asks it to email that organizer a DECLINE; pass notify: false to drop one quietly. That is the server scheduling layer, not a compose tool, so it needs no send_draft call.' +
          ' Deleting a whole event is irreversible and only the event\'s UID and the url of the resource deleted are echoed back: a calendar event does not go to Trash the way an email does, and this tool reads the record only to find it and to refuse a repeating event, returning none of its content. Call get_calendar_event first if there is any chance the id is wrong — that response is the only copy you will have, and it is also how you find out whether anyone is about to be mailed.' +
          ' A COLLECTION THAT FAILED TO LIST DOES NOT BLOCK THE DELETE: when an entry in the account\'s calendar home came back broken, this call still destroys the copy it found in a collection that did answer, and the response carries a trailing "Note:" line whose subject ends "' + BROKEN_COLLECTION_PHRASE + '" (the subject counts them: "a collection …", or "N collections …"; the line itself continues past the path) naming what it could not look in — so where the SAME UID also exists in the collection that failed, that copy survives. A "Calendar event not found" error carries the same path.',
        inputSchema: {
          type: 'object',
          properties: {
            eventId: {
              type: 'string',
              description: 'ID of the event to delete, or equivalently the `url` from a list_calendar_events row — the two name the same record, destroy the same amount, and are both refused when it repeats unless `occurrence` is passed. The id is checked only for whether it repeats: a wrong id that names a real single event still deletes it, and can mail its attendees or organizer (see notify).' + CALENDAR_EVENT_ID_DESC,
            },
            notify: {
              type: ['boolean', 'string'],
              description: lenientBool('Whether the server\'s scheduling mail runs for this delete: a cancellation to the attendees of an event you organise, or a decline to the organizer of an invitation you received. Omitted, it is on only when the event has not ended and, for an event you organise, at least one attendee is mailed, that is, not shown `silent: true` by get_calendar_event; for an invitation you received it is on until the event ends. It is off for an event with no organizer, whose attendees were never mailed. Even on, the server may send nothing for an event that ended long ago. false suppresses both the cancellation and the decline (Scheduling-Enabled: F and Schedule-Reply: F request headers). Accepted with occurrence and unused there, since that path refuses any series with attendees or an organizer. The response says what was asked of the server and why; it cannot say whether mail went'),
            },
            occurrence: {
              // 'null' is admitted because it reads as omitted; a validating client would refuse it first.
              type: ['string', 'null'],
              description: 'Delete ONE occurrence of the repeating event eventId names, instead of refusing. Pass the `recurrenceId` of that occurrence\'s list_calendar_events row; the row without one is the series\' first occurrence, which is refused. Accepted spellings are those of create_calendar_event\'s start: a date-only value (YYYY-MM-DD) for an all-day series and only for one; a Z or UTC-offset instant; or a time with no Z/offset, read on the ' + CONFIGURED_TIMEZONE + ' clock, as list_calendar_events shows `recurrenceId`; a clock that zone skips when daylight saving starts is refused, since it names no occurrence. An occurrence that has been MOVED is identified by its recurrenceId, not its start, and is refused anyway, since an occurrence edited on its own is not deleted here. REFUSED, with nothing deleted: on an event that does not repeat (it never falls back to deleting the whole event); when the value is not an occurrence the calendar server lists for the series (one already deleted included); for an occurrence away from the series\' own start time of day (a BYHOUR rule or a clock change can put real ones there; this server removes only those at the start\'s time), or in the second pass through an hour the series\' own zone repeats; on a series with attendees or an organizer, one that lists extra dates (RDATE) or excludes by rule (EXRULE), one whose start has no time zone or one this server cannot resolve, one whose edited occurrences cannot be read, and one whose components are not nested the way iCalendar requires; for an occurrence an EXDATE of the series already excludes; for the FIRST occurrence of any series, so no series is left empty; and for any occurrence while the calendar server does not list the first occurrence, unedited, at the start this server reads from the stored event (it is gone or edited on its own), which also catches a stored time-zone definition that disagrees with this server\'s zone data. null reads as omitted; an empty string or a non-string is refused.',
            },
          },
          required: ['eventId'],
        },
      },
      {
        name: 'respond_to_calendar_event',
        description:
          'Answer an invitation in this account\'s calendar: accepted, declined or tentative.' +
          ' SENDS MAIL: answering emails the organizer your reply, one email for each of your addresses it answers. Fastmail\'s calendar server sends it as soon as the answer is written, with no send_draft call.' +
          ' Only your own attendee status changes: every other attendee, the time, the alarms and every other line of the event stay exactly as stored. "Your" addresses are the ones in this account\'s calendar address set; where the invitation lists you under more than one of them, each is answered. Answering with the status you already have writes nothing, sends nothing and returns `unchanged: true`; otherwise the result\'s `answered` lists the addresses answered.' +
          ' REFUSED, with nothing written: a repeating event (an answer would answer every occurrence, and one occurrence cannot be answered here; use the Fastmail web interface); an event that has already ended, judged in the configured zone, or whose time cannot be read; your own event (its organizer is one of your addresses); an event with no organizer address; an event that does not list any of your addresses; a cancelled event; and one whose organizer, or whose line for you, carries a SCHEDULE-AGENT other than SERVER. For the last two, and for an address outside your set, the calendar server would mail nobody. An ambiguous id, an id matched to a record that did not come back whole, and an event nested inside another component are refused as update_calendar_event refuses them.' +
          ' Nothing else about an invitation can be changed here: update_calendar_event\'s participants would replace every attendee.' +
          ' A COLLECTION THAT FAILED TO LIST DOES NOT BLOCK THE ANSWER: the call still answers the copy it found, and the response carries a trailing "Note:" line whose subject ends "' + BROKEN_COLLECTION_PHRASE + '" naming what it could not look in. A "Calendar event not found" error carries the same path.',
        inputSchema: {
          type: 'object',
          properties: {
            eventId: {
              type: 'string',
              description: 'ID of the event to answer, or equivalently the `url` from a list_calendar_events row; both resolve to the same record.' + CALENDAR_EVENT_ID_DESC,
            },
            response: {
              type: 'string',
              enum: ['accepted', 'declined', 'tentative'],
              description: 'Your answer. Read in any case.',
            },
          },
          required: ['eventId', 'response'],
        },
      },
      {
        name: 'list_identities',
        description: "List the sending identities: name, email, replyTo, and the configured signature as textSignature/htmlSignature when it has one (a blank one is omitted). replyTo, and verbose's bcc, are arrays of {name, email}. AN IDENTITY'S email MAY BE A WILDCARD PATTERN (\"*@example.com\"): it verifies and signs any address in that domain, but the pattern itself is refused as a from value; pass a concrete address in its domain. The signature is never added for you: put {{signature}} where the message ends in a draft_email body (or an edit_draft body with expandSignature:true), or write it in yourself. " + SIGNATURE_IS_SIGN_OFF_DESC + " raw=true returns the JMAP identities.",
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
          'Set, replace or clear the Fastmail memo on one message: the private note Fastmail\'s apps show on it. Non-blank text sets the memo, replacing any it has; empty or blank text clears it.' +
          ' The memo is written as Fastmail\'s web client writes one: a message of its own in the Memos mailbox, linked to this exact copy of the message, with $hasmemo set on the message. A replace writes the new memo before it removes the old ones, so a failure never loses the memo. Only memo messages linked to this copy are ever removed; another copy of the same message keeps its own memo.' +
          ' REFUSED, with nothing written: a draft (editing a draft gives it a new Message-ID, which would cut the memo loose), a message with no Message-ID, a message that is itself a memo, a set on an account with no Memos mailbox, text with no visible characters, and any write when the lookup of the current memo fails. A memo is only removed when its removal can be echoed exactly, so a write is also refused when a current memo is filed in another mailbox as well, is not a single text/plain part, or came back truncated or with an encoding problem, or when the server leaves its text out.' +
          ' Returns { memoId } for a set, plus previousMemos when it replaced one. previousMemos lists the text of every memo removed, so a removed memo can be set again. A clear returns { previousMemos }; { noMemoFound: true } when the message was marked as having a memo but none was found (the mark is removed); or { unchanged: true } when it had neither. When part of the write did not go through, failed says which part and what was left; when a removal got no usable answer, possiblyRemovedMemos holds the text of the memos it tried to remove. Nothing is retried.' +
          ' Memo messages themselves still appear in list, search and thread results. A memo the server filed in another thread is not found: a set then leaves two memos, and a clear leaves that one in place.',
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'ID of the email the memo is on',
            },
            text: {
              type: 'string',
              description: 'The memo\'s text, as plain text; "" or only whitespace clears the memo',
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
        description: 'List an email\'s parts, as raw JMAP part objects (partId, blobId, type, size, name, disposition, cid) rather than the simplified shape the read tools return. An emailId that matches no message is refused, not answered with an empty list. ' + UNION_SCOPE_DESC + ' A body-embedded part usually reports disposition:null rather than "inline", and nothing in this raw listing tells it apart from a genuinely attached file — the derived isInline flag lives only in get_email (and get_thread with includeBodies), so cross-check there before acting on an entry, e.g. before handing its blobId to edit_draft removeAttachments, which would strip an image the body still displays. ' + MINTED_CID_NONDURABILITY + ' This listing is where an attachmentId comes from: pass back an entry\'s partId or blobId — those are the durable handles, to download_attachment and to an attachments item that attaches this part to a new message (emailId + attachmentId, which needs FASTMAIL_ALLOW_BLOB_ATTACH). This listing is also what download_attachment\'s entry numbers count from: its first entry is attachmentId "0". Entry numbers are read-only and positional — they shift whenever the listing does, and attaching a part to outgoing mail rejects one.',
        inputSchema: {
          type: 'object',
          properties: {
            emailId: {
              type: 'string',
              description: 'ID of the email',
            },
            raw: {
              type: ['boolean', 'string'],
              description: lenientBool('Return the JMAP attachments array alone. This is a SET escape, not a shape escape: the entries here are already raw JMAP objects, so raw changes only WHICH parts are listed — it drops the body-embedded parts that the JMAP attachments array does not contain. How many were withheld is reported as a separate second message, so the JSON itself stays parseable. download_attachment entry numbers always count from the full listing, so a raw listing is not an index basis.'),
            },
          },
          required: ['emailId'],
        },
      },
      {
        name: 'download_attachment',
        description: 'Download an email attachment. If path is provided, saves the file to disk and returns the file path and size. A file already at that path is OVERWRITTEN without asking, and the result then says it replaced an existing file. Otherwise returns a download URL.',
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
              description: `DESTINATION file path to WRITE the attachment to. This is the opposite direction from the compose tools' attachments[].path, which is a SOURCE file read under FASTMAIL_ATTACH_DIR; this one is written under FASTMAIL_DOWNLOAD_DIR. May be absolute or relative; relative paths resolve against ${getDownloadDir() || '~/Downloads/fastmail-mcp/'} (configurable via FASTMAIL_DOWNLOAD_DIR), so a bare filename lands there in one step. Absolute paths must fall within that directory; traversal or symlink escape outside it is rejected for security. To save directly into your own location, set FASTMAIL_DOWNLOAD_DIR to that root. Parent directories will be created automatically.`,
            },
          },
          required: ['emailId', 'attachmentId'],
        },
      },
      {
        name: 'get_thread',
        description: 'Get all emails in a conversation thread. Returns simplified format (metadata + preview, no bodies) unless you set includeBodies=true, which returns each message\'s text body in the SAME call — use it (ideally with stripQuoted=true) to read or transcribe a whole conversation instead of issuing one get_email per message. Use raw=true for original JMAP response. ' + MEMO_FIELD_DESC + ' The date field is rendered in local time with a UTC offset (e.g. 2026-03-02T08:00:00+10:00), not UTC; raw=true returns the canonical JMAP UTC time. ' + SENT_AT_DESC + ' ' + LOCATION_FIELDS_DESC + ' ' + PREVIEW_SIZE_DESC + ' Drafts are excluded by default (asymmetric by design — a draft reply is noise when reading a conversation); when any are present a note reports how many are hidden so you can tell a draft reply already exists (not under raw=true, whose output stays pure JSON, so there drafts are hidden silently unless you pass includeDrafts). A draft that now lives only in Trash is neither shown nor counted (it is not an active draft). Set includeDrafts=true to include them. By default this tool fetches no attachment parts. ' + COMPACT_ATTACHMENT_DESC + ' Under includeBodies each message gains its attachment entries too. ' + UNION_SCOPE_DESC + ' ' + INLINE_PAIR_DESC + ' ' + FIELDS_TOOL_DESC,
        inputSchema: {
          type: 'object',
          properties: {
            threadId: {
              type: 'string',
              description: 'ID of the thread/conversation',
            },
            includeDrafts: {
              type: ['boolean', 'string'],
              description: lenientBool('Include draft messages in the thread (default: false, drafts excluded; a note still reports how many were hidden, except under raw). Note: search_emails/list_emails differ on BOTH axes — they use excludeDrafts AND include drafts by default.'),
            },
            includeBodies: {
              type: ['boolean', 'string'],
              description: lenientBool('Return each message\'s text body (bodyText) alongside its metadata, turning an N-message conversation read into one call. HTML bodies are not returned here (that is where the size risk lives; only raw=true carries an HTML-only message\'s HTML). A message with no non-empty plain-text part comes back as its HTML converted to text, flagged bodyTextFromHtml:true with its bodyHtmlSize, and that text counts toward the cap like any body. When no bodyText can be returned, bodyTextUnavailable is a sentence saying why and what to read instead. Drafts (with includeDrafts) are never converted. Hidden drafts are excluded before bodies are read, so an in-progress reply never lands in a transcription. The combined bodies are capped at 100000 bytes: over that the call fails with a message naming the largest messages and telling you to add stripQuoted=true or fetch them individually, rather than silently truncating a body. This mode also adds each message\'s attachment entries, which are extra payload the cap does NOT measure — it counts bodies only. Attachment bytes are never inlined, but the entries themselves carry sender-supplied names and Content-IDs of unbounded length, so on a thread with many attachment-heavy messages project them away with fields (e.g. fields:["id","from","date","bodyText"]).'),
            },
            stripQuoted: {
              type: ['boolean', 'string'],
              description: lenientBool('Requires includeBodies. Strips quoted history from every returned body, so the response is each message\'s new text only — the shape most read-a-conversation tasks want. Quotes stripped from the oldest message may be the only copy of earlier mail; re-read it without stripQuoted if needed. ' + STRIP_QUOTED_DESC),
            },
            fields: fieldsSchemaProperty(),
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
        description: 'Mark several emails read or unread in one write (their $seen keyword); nothing else changes, and only the ids given, not their conversations. If the server rejects some ids, the call fails saying how many succeeded and why the rest failed, and the ones updated stay updated; if it rejects the whole write, it fails with the server\'s error and nothing changes.',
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
        description: 'Pin or unpin several emails in one write (their $flagged keyword); nothing else changes, and only the ids given, not their conversations. If the server rejects some ids, the call fails saying how many succeeded and why the rest failed, and the ones updated stay updated; if it rejects the whole write, it fails with the server\'s error and nothing changes.',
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
        description: 'Move several emails to a mailbox. ' + membershipReplaceDesc('bulk_add_labels') + ' ' + SEEN_AGGREGATE_DESC,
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
        description: 'Delete several emails by moving them to Trash.' + TRASH_REPLACES_MEMBERSHIP_DESC + ' ' + SEEN_AGGREGATE_DESC,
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
        description: 'Add labels (mailboxes) to several emails, keeping the ones they have.' + LABEL_NAMESPACE_DESC,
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
        description: 'Test bulk_mark_read on up to 10 recent Inbox messages. The default dry run writes nothing and lists them with their read state. dryRun:false WRITES to those real messages: it marks them all read, then marks unread again the ones that were unread, so each ends as it was; one whose read state was not reported is left out and listed as excluded. If the second step fails, some can be left read; the result reports each step. receivedAt and each step\'s timestamp are in the configured zone with their offset.',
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

const PREVIEW_SOURCES: PreviewSources = {
  mail: initializeClient,
  contacts: initializeContactsCalendarClient,
  calendar: () => {
    const davClient = initializeCalDAVClient();
    if (!davClient) throw new InvalidInputError('CalDAV not configured.');
    return davClient;
  },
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
        const { eventId } = args as any;
        if (eventId == null) {
          throw new McpError(ErrorCode.InvalidParams, 'eventId is required');
        }
        const davClient = initializeCalDAVClient();
        if (!davClient) {
          throw new McpError(ErrorCode.InvalidRequest, 'CalDAV not configured. Set FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD in the environment or in ~/.fastmail-mcp/.env.');
        }
        const { event, otherCopies, addressedByUrl, addressCollision, unreadableCopies, brokenCollections } = await davClient.getCalendarEventById(eventId);
        // The `otherCopies` merge lives in calendarEventBody rather than here: it is a branch,
        // and a branch in this switch has no test harness (#101).
        const body = calendarEventBody(event, otherCopies, unreadableCopies);
        return {
          content: [{ type: 'text', text: `${toolJson(body)}${buildAmbiguousEventNote(otherCopies, addressedByUrl, addressCollision)}${buildUnusableCopiesNote(unreadableCopies)}${buildEtcGmtZoneNote([event])}${buildMalformedStructureNote([event])}${buildBrokenCollectionNote(brokenCollections, 'read')}` }],
        };
      }

      case 'create_calendar_event': {
        const { calendarId, title, description, start, end, location, timeZone, transparency, notify } = args as any;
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
          calendarId, title, description, start, end, location, participants, timeZone, transparency, notify,
        });
        return { content: [{ type: 'text', text: `Calendar event created. Event ID: ${result.eventId}.${describeCreateCalendarEventResult(result)}${buildBrokenCollectionNote(result.brokenCollections, 'create')}` }] };
      }

      case 'update_calendar_event': {
        const { eventId, title, description, start, end, location, timeZone, transparency, notify } = args as any;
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
        if (title === undefined && description === undefined && start === undefined && end === undefined && location === undefined && participants === undefined && timeZone === undefined && transparency === undefined && notify === undefined && !hasClearFields) {
          throw new McpError(ErrorCode.InvalidParams, 'At least one field to update must be provided (title, description, start, end, location, participants, timeZone, transparency, clearFields, or notify)');
        }
        const davClient = initializeCalDAVClient();
        if (!davClient) {
          throw new McpError(ErrorCode.InvalidRequest, 'CalDAV not configured. Set FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD in the environment or in ~/.fastmail-mcp/.env.');
        }
        const fields = { title, description, start, end, location, participants, clearFields, timeZone, transparency, notify };
        const result = await davClient.updateCalendarEvent(eventId, fields);
        return { content: [{ type: 'text', text: `Calendar event updated. Event ID: "${describeUntrustedAt(result.eventId, CALENDAR_UID_ECHO_LIMIT)}"${describeUpdateCalendarEventResult(result)}${buildBrokenCollectionNote(result.brokenCollections, 'write')}` }] };
      }

      case 'delete_calendar_event': {
        const { eventId, occurrence, notify } = args as any;
        if (eventId == null) {
          throw new McpError(ErrorCode.InvalidParams, 'eventId is required');
        }
        const davClient = initializeCalDAVClient();
        if (!davClient) {
          throw new McpError(ErrorCode.InvalidRequest, 'CalDAV not configured. Set FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD in the environment or in ~/.fastmail-mcp/.env.');
        }
        const deleted = await davClient.deleteCalendarEvent(eventId, occurrence, notify);
        return { content: deleteCalendarEventContent(deleted, buildBrokenCollectionNote(deleted.brokenCollections, 'write')) };
      }

      case 'respond_to_calendar_event': {
        const { eventId, response } = args as any;
        if (eventId == null) {
          throw new McpError(ErrorCode.InvalidParams, 'eventId is required');
        }
        const davClient = initializeCalDAVClient();
        if (!davClient) {
          throw new McpError(ErrorCode.InvalidRequest, 'CalDAV not configured. Set FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD in the environment or in ~/.fastmail-mcp/.env.');
        }
        const { brokenCollections, ...answer } = await davClient.respondToCalendarEvent(eventId, response);
        return { content: [{ type: 'text', text: `${toolJson(answer)}${buildBrokenCollectionNote(brokenCollections, 'write')}` }] };
      }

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
        // Strict, not the lenient coerceStringArray: that one would send `emailIds: [null]`
        // as the literal id "null", reported as notFound, which this tool promises means
        // the server did not know the id.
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
        const mailboxIds = coerceStringArray((args as any).mailboxes);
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
        const mailboxIds = coerceStringArray((args as any).mailboxes);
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
        const emailIds = coerceStringArray((args as any).emailIds);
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
        const emailIds = coerceStringArray((args as any).emailIds);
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
        const emailIds = coerceStringArray((args as any).emailIds);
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
        const emailIds = coerceStringArray((args as any).emailIds);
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
        const emailIds = coerceStringArray((args as any).emailIds);
        const mailboxIds = coerceStringArray((args as any).mailboxes);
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
        const emailIds = coerceStringArray((args as any).emailIds);
        const mailboxIds = coerceStringArray((args as any).mailboxes);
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