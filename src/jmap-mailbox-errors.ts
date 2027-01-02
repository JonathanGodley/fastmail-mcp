import { describeUntrusted, joinCapped } from './coerce.js';
import { buildMailboxPathMap, MAILBOX_PATH_SEPARATOR, mailboxLabel, normalizeMailboxSegment } from './jmap-mailbox-paths.js';

// Cap the mailbox names listed in a not-found error so a large account doesn't
// produce a huge message; the list_mailboxes pointer keeps a truncated list actionable.
const MAILBOX_LIST_CAP = 30;

// The shared "Valid: …" tail listing known mailboxes as PATHS (the vocabulary the ambiguity
// errors use), capped. Each VALUE is sanitised here, never the finished sentence the call
// sites append (#131). A path cut by the cap stops being pasteable; accepted, since the
// tail points at list_mailboxes.
function mailboxListHint(mailboxes: any[]): string {
  const { paths } = buildMailboxPathMap(mailboxes || []);
  const entries = (mailboxes || [])
    .filter(mb => mb && typeof mb.name === 'string')
    .map(mb => {
      const label = describeUntrusted(mailboxLabel(mb, paths));
      return mb.role ? `${label} (${describeUntrusted(mb.role)})` : label;
    });
  const shown = entries.slice(0, MAILBOX_LIST_CAP);
  let list = shown.join(', ');
  if (entries.length > shown.length) {
    list += `, …and ${entries.length - shown.length} more — call list_mailboxes for the full list`;
  }
  return `Use an id, a role (inbox/archive/sent/drafts/trash/junk), a name, or a full path (Parent/Child). Valid: ${list}`;
}

export function formatMailboxNotFound(input: string, mailboxes: any[]): string {
  return `Mailbox "${describeUntrusted(input)}" not found. ${mailboxListHint(mailboxes)}`;
}

// A name shared by several mailboxes is NOT a typo, so it never renders as "not found".
// `candidates` are RAW paths, so each is sanitised here (contrast formatMailboxNameVsPath).
export function formatMailboxAmbiguous(input: string, candidates: string[]): string {
  return `Mailbox "${describeUntrusted(input)}" is ambiguous: ${candidates.length} mailboxes share that name. ` +
    `Retry with one of their full paths, or with an id. Candidates: ${joinCapped(candidates.map(describeUntrusted))}`;
}

// The other ambiguity: one reference is BOTH a folder name containing the separator and a
// path to a different mailbox. Only an id separates them, so "retry with a full path" would
// be wrong advice. `candidates` are already-composed descriptions whose values were
// sanitised where built; re-describing them would truncate the whole sentence.
export function formatMailboxNameVsPath(input: string, candidates: string[]): string {
  return `Mailbox "${describeUntrusted(input)}" is ambiguous: it is both the name of one folder and the path to a different ` +
    `mailbox, and a path cannot tell those apart. Retry with the id of the one you mean. ` +
    `Candidates: ${joinCapped(candidates)}`;
}

// Both sides of a name/path collision render as the SAME path string, so each is described
// for what it is and carries the id, the one form that picks either.
export function describeFlatCandidate(mb: any): string {
  return `folder named "${describeUntrusted(normalizeMailboxSegment(mb?.name))}" (id: ${describeUntrusted(mb?.id)})`;
}

export function describeNestedCandidate(mb: any, paths: Map<string, string>): string {
  const path = paths.get(mb?.id);
  // Sanitised per SEGMENT, so a long path is not cut off mid-way.
  const nesting = path
    ? path.split(MAILBOX_PATH_SEPARATOR).map(describeUntrusted).join(' > ')
    : describeUntrusted(mb?.id);
  return `nested folder ${nesting} (id: ${describeUntrusted(mb?.id)})`;
}

// Distinct from "not found" and "ambiguous": the tree itself is unwalkable.
export function formatMailboxUnwalkable(input: string, id: string): string {
  return `Mailbox "${describeUntrusted(input)}" could not be resolved as a path: mailbox "${describeUntrusted(id)}" has a parent chain that never reaches ` +
    `a top-level mailbox (a loop, or a parent missing from the mailbox list), so full paths cannot be computed. ` +
    `Refer to the mailbox by id, role, or name instead.`;
}

// The multi-input messages for the label arrays name EVERY failed value in one message, in
// separate buckets because each calls for a different correction.


export function formatMailboxesNotFound(unresolved: string[], mailboxes: any[]): string {
  const listed = joinCapped(unresolved.map(v => `"${describeUntrusted(v)}"`));
  return `Mailbox(es) not found: ${listed}. ${mailboxListHint(mailboxes)}`;
}

export interface MailboxResolutionFailures {
  notFound: string[];
  ambiguous: Array<{ input: string; candidates: string[] }>;
  // A folder name AND a different mailbox's path. Separate from `ambiguous` because only an
  // id fixes it.
  nameVsPath: Array<{ input: string; candidates: string[] }>;
  unwalkable: Array<{ input: string; id: string }>;
}

export function formatMailboxesNotResolved(failures: MailboxResolutionFailures, mailboxes: any[]): string {
  const parts: string[] = [];
  if (failures.notFound.length > 0) {
    const listed = joinCapped(failures.notFound.map(v => `"${describeUntrusted(v)}"`));
    parts.push(`Mailbox(es) not found: ${listed}.`);
  }
  if (failures.ambiguous.length > 0) {
    // Raw paths, so each is described; nameVsPath below carries composed descriptions.
    const listed = joinCapped(
      failures.ambiguous.map(a => `"${describeUntrusted(a.input)}" matches ${joinCapped(a.candidates.map(describeUntrusted))}`),
      '; ',
    );
    parts.push(`Ambiguous mailbox name(s) — retry with a full path or an id: ${listed}.`);
  }
  if (failures.nameVsPath.length > 0) {
    const listed = joinCapped(
      failures.nameVsPath.map(a => `"${describeUntrusted(a.input)}" matches ${joinCapped(a.candidates)}`),
      '; ',
    );
    parts.push(
      `Mailbox reference(s) that name a folder and describe a path to a different mailbox — ` +
      `retry with an id, which is the only form that tells them apart: ${listed}.`,
    );
  }
  if (failures.unwalkable.length > 0) {
    const listed = joinCapped(
      failures.unwalkable.map(u => `"${describeUntrusted(u.input)}" (blocked by mailbox "${describeUntrusted(u.id)}")`),
    );
    parts.push(
      `Mailbox path(s) unresolvable because a parent chain never reaches a top-level mailbox: ${listed}. ` +
      'Refer to those by id, role, or name.',
    );
  }
  return `${parts.join(' ')} ${mailboxListHint(mailboxes)}`;
}
