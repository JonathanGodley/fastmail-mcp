import { EMAIL_SORT_VALUES } from './jmap-email-filters.js';
import { excludedCountPhrase, UNCONFIRMED_COUNT_PHRASE, NOT_EXCLUDED_PHRASE } from './response-formatters.js';
import { MEMO_FIELD_DESC } from './memo.js';
import { CONFIGURED_TIMEZONE } from './index-env.js';
import { lenientBool, MAILBOX_REF_FORMS, POSITION_TOOL_DESC, LENIENT_LIST_DESC, MAILBOX_LIST_COMMA_DESC } from './index-shared-descriptions.js';
import { SENT_AT_DESC, LOCATION_FIELDS_DESC, PREVIEW_SIZE_DESC, COMPACT_ATTACHMENT_DESC, FIELDS_TOOL_DESC, fieldsSchemaProperty } from './index-email-read-descriptions.js';

// search_emails' after/before (#269); list_calendar_events and snooze_email word their own.
const RELATIVE_DATE_PARAM_DESC =
  'A relative date is the local date it names, read like a date: today, yesterday, tomorrow, or a whole number ' +
  'up to 9999 then d, w, m or y (7d, 2w, 3m, 1y) counted back from today in that zone; + counts ahead (+7d) and - ' +
  'is the same as none. Months and years step the calendar, clamped to the month\'s last day. A trailing "Note:" ' +
  'line gives the instant each relative bound resolved to.';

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

const LIST_SENT_AT_DESC =
  SENT_AT_DESC + ' Here sentAt appears only when named in fields, e.g. fields:["id","date","sentAt"].';

const FIELDS_LIST_DESC =
  ' bodyText, bodyTextFromHtml, bodyHtml, attachments, forwardedMessageId and sourceEmailId are accepted but never filled here: use hasAttachment, isForwarded and bodyTextSize (a projected bodyTextSize brings bodyHtmlSize along on a message with no plain-text part), or read get_email.';

const POSITION_PARAM_DESC =
  'Results to skip: a 0-based offset into the full match set, and the way past `limit` (limit:50, then position:50, position:100). Pass the previous response\'s `nextPosition` rather than computing it, and keep the same filters, sortBy and ascending on every page. The Trash/Spam withheld-count note covers the whole match set and repeats on every page, so never add notes up across pages. A position past the end returns an empty page with the real total. A whole number, 0 or more.';

function positionSchemaProperty() {
  return {
    type: ['number', 'string'],
    description: POSITION_PARAM_DESC,
  };
}

export const LIST_EMAILS_TOOLS = [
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
];

export const SEARCH_EMAILS_TOOLS = [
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
];
