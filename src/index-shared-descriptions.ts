import { LENIENT_BOOL_DESC } from './coerce.js';
import { MAX_ICAL_FIELD_BYTES, MAX_ICAL_TOTAL_BYTES } from './ical-limits.js';

// The calendar text bounds, rendered once in KB for the tool descriptions so the
// documented numbers can never drift from the numbers actually enforced.
export const MAX_ICAL_FIELD_KB = MAX_ICAL_FIELD_BYTES / 1024;
export const MAX_ICAL_TOTAL_KB = MAX_ICAL_TOTAL_BYTES / 1024;

// How an `attachmentId` names a part, shared by download_attachment and an attachments
// item because one resolver serves both; the one difference (entry numbers) is stated here.
export const ATTACHMENT_REF_DESC =
  'One of four forms, tried in this order against every part: (1) a partId from get_email_attachments; (2) a blobId; (3) cid:<value> for an embedded image, with the cid from get_email (only the first "cid:" is stripped); (4) an entry number counting from 0 in the get_email_attachments listing. So digits match a partId first, since partIds are digit strings. ' +
  'A cid: value matching several parts, or a number with anything else in it, is refused. Entry numbers shift with the listing: download_attachment accepts one, but attaching to outgoing mail refuses a reference that resolved only as an entry number. Prefer a partId or blobId wherever you reuse it.';

// Wrap a boolean parameter's description with LENIENT_BOOL_DESC. Adds sentence-ending
// punctuation first when the description lacks it, so the two clauses don't run
// together — the descriptions are not uniformly punctuated.
export function lenientBool(description: string): string {
  // Look past a trailing bracket before deciding: "...by default.)" is already stopped,
  // while "...(default: true)" is not.
  const needsStop = !/[.!?]$/.test(description.trimEnd().replace(/[)\]]+$/, ''));
  return description + (needsStop ? '.' : '') + LENIENT_BOOL_DESC;
}

// The forms every mailbox-taking parameter accepts, scalar and array alike. They resolve
// through a single matcher, so they are written once. The role sentence is the one silent
// case: every other misreading is refused by an error that names the fix.
export const MAILBOX_REF_FORMS =
  'An id, a role (inbox, archive, sent, drafts, trash, junk), a folder name, or a "/"-separated path such as Archive/2026/Receipts, as list_mailboxes shows it; names and paths ignore case. ' +
  'A role wins over a folder of the same name, which is then reached by its id, or by its path if nested. ' +
  'An unknown or ambiguous value is refused, saying what to use.';

// The string forms a lenient list parameter accepts, appended to its description: the
// widened type says a string is accepted but not WHICH strings (#98). The OBJECT-item lists
// (attachments, the contact entry lists) read a whole-value string ONLY as a JSON array, so
// they take LENIENT_OBJECT_LIST_DESC instead; promising them a comma-separated list would
// advertise a shape that errors.
//
// Declared in a module that imports none of the descriptions that append it: those are
// `const` initialisers, and one evaluated before this constant would hit the temporal dead
// zone.
//
// `participants` says it in its own words, deliberately: its sentence carries a worked JSON
// example of the object shape. Do not replace it with a constant for uniformity.
//
// Guarded by the `array-side schema drift guard` in src/built-server-array-schema.test.ts, which states
// its own bounds.
export const LENIENT_LIST_DESC =
  ' Accepts an array, or a single value, comma-separated string or JSON-encoded array as one string.';

export const MAILBOX_LIST_COMMA_DESC =
  ' A string splits on every comma, so a name or path containing one must go in an array.';

// The denial is spelled out: a caller who has just read the comma-separated form on a sibling
// parameter is exactly the one who will try it here.
export const LENIENT_OBJECT_LIST_DESC =
  ' Accepts an array, or a JSON-encoded array as one string; a comma-joined string is not accepted.';

// Paging: one sentence in each tool description, the full contract in the parameter
// description. (#51)
export const POSITION_TOOL_DESC =
  'Results are one page: the summary line gives the total number of matches and, while more remain, a `nextPosition` to pass back as `position`. No `nextPosition` means you have seen every match.';

export const SIGNATURE_IS_SIGN_OFF_DESC =
  '{{signature}} is the sign-off: it expands to the identity\'s signature, closing line included ("Kind regards," and the name), so write no closing line of your own above it unless list_identities shows a signature without one.';
