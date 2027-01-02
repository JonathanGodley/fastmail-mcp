import { InvalidInputError } from './coerce.js';
import type { JmapClientMembers } from './jmap-client-members.js';
import { describeFlatCandidate, describeNestedCandidate, formatMailboxAmbiguous, formatMailboxesNotFound, formatMailboxesNotResolved, formatMailboxNameVsPath, formatMailboxNotFound, formatMailboxUnwalkable } from './jmap-mailbox-errors.js';
import type { MailboxResolutionFailures } from './jmap-mailbox-errors.js';
import { buildMailboxPathMap, MAILBOX_PATH_SEPARATOR, mailboxLabel, normalizeMailboxSegment } from './jmap-mailbox-paths.js';

export type MailboxResolveClient = Pick<JmapClientMembers, 'getMailboxes'>;

/**
 * The outcome of resolving ONE mailbox reference.
 *
 * RETURNED rather than thrown: `resolveMailbox` throws on the spot, while the label arrays
 * aggregate every failure into one error.
 *
 *   { mailbox }              resolved.
 *   { ambiguous, candidates} a flat name matched several mailboxes; `candidates` are paths.
 *   { ambiguous, candidates, nameVsPath } one folder's name AND a different mailbox's path;
 *                            only an id separates them, so `candidates` are descriptions.
 *   { unwalkable, id }       a parent chain never reached the root. Not "not found": a
 *                            corrupt tree is not a caller typo.
 *   undefined                a genuine miss.
 */
export type MailboxMatch =
  | { mailbox: any }
  | { ambiguous: string; candidates: string[]; nameVsPath?: true }
  | { unwalkable: true; id: string };

// Exact-only mailbox match, in resolution order:
//   1. exact id       case-SENSITIVE: a JMAP id is an opaque token.
//   2. role           case-insensitive.
//   3. exact flat name case-insensitive.
//   4. `/`-joined path root-anchored, every segment case-insensitive.
//
// A flat name matching exactly one mailbox WINS over the path reading, so a name containing
// "/" stays reachable, UNLESS the path resolves to a DIFFERENT mailbox: then it is ambiguous,
// since a wrong write destination is worth a retry to avoid.
//
// NO substring matching (an injection-steering primitive on write paths). A custom mailbox
// named after a role is shadowed by the role branch, which is accepted.
//
// Input is normalised HERE, and the path walk lives here, so the single-mailbox params and
// the label arrays accept one vocabulary.
export function findMailboxExact(mailboxes: any[], input: string): MailboxMatch | undefined {
  const list = mailboxes || [];
  const raw = String(input).trim();
  const byId = list.find(mb => mb && mb.id === raw);
  if (byId) return { mailbox: byId };
  const lower = raw.toLowerCase();
  const byRole = list.find(mb => mb && typeof mb.role === 'string' && mb.role.toLowerCase() === lower);
  if (byRole) return { mailbox: byRole };
  const byName = list.filter(mb => mb && normalizeMailboxSegment(mb.name).toLowerCase() === lower);
  if (byName.length > 1) {
    const { paths } = buildMailboxPathMap(list);
    return { ambiguous: raw, candidates: byName.map(mb => mailboxLabel(mb, paths)) };
  }

  // A leading, trailing or doubled separator leaves an empty segment: not a path, rather than
  // a guess at which slash was meant. A unique flat name can still win below.
  const rawSegments = raw.includes(MAILBOX_PATH_SEPARATOR)
    ? raw.split(MAILBOX_PATH_SEPARATOR).map(normalizeMailboxSegment)
    : undefined;
  const segments = rawSegments && !rawSegments.some(s => s === '') ? rawSegments : undefined;

  // BEFORE the flat-name tie-break, which depends on what the path resolves to.
  let paths = new Map<string, string>();
  let unpathable: string[] = [];
  let matches: any[] = [];
  if (segments) {
    const target = segments.join(MAILBOX_PATH_SEPARATOR).toLowerCase();
    ({ paths, unpathable } = buildMailboxPathMap(list));
    matches = list.filter(mb => {
      const p = mb && paths.get(mb.id);
      return typeof p === 'string' && p.toLowerCase() === target;
    });
  }

  if (byName.length === 1) {
    const flat = byName[0];
    const collidingWith = matches.filter(mb => mb.id !== flat.id);
    if (collidingWith.length === 0) return { mailbox: flat };
    return {
      ambiguous: raw,
      nameVsPath: true,
      candidates: [describeFlatCandidate(flat), ...collidingWith.map(mb => describeNestedCandidate(mb, paths))],
    };
  }

  if (!segments) return undefined;
  if (matches.length === 1) return { mailbox: matches[0] };
  if (matches.length > 1) return { ambiguous: raw, candidates: matches.map(mb => mailboxLabel(mb, paths)) };

  // The path matched nothing. A broken chain elsewhere is blamed only when it plausibly IS
  // the cause (no mailbox has a path, or a named segment is unpathable); otherwise a typo
  // would be told paths cannot be computed.
  if (unpathable.length > 0) {
    if (paths.size === 0) return { unwalkable: true, id: unpathable[0] };
    const named = new Set(segments.map(s => s.toLowerCase()));
    const blamed = unpathable.find(id => {
      const mb = list.find(m => m && m.id === id);
      return !!mb && named.has(normalizeMailboxSegment(mb.name).toLowerCase());
    });
    if (blamed) return { unwalkable: true, id: blamed };
  }
  return undefined;
}

// The mailboxes OTHER than `idMatch` that the trimmed `raw` names by role, flat name or path,
// under any reading, ignoring precedence: the destroy path refuses when id-first order hid one (#252).
export function mailboxesShadowedById(mailboxes: any[], raw: string, idMatch: any): any[] {
  const lower = raw.toLowerCase();
  const { paths } = buildMailboxPathMap(mailboxes);
  // No empty-segment guard: a path has one only where a name has a leading, trailing or doubled "/", and
  // matching it then over-refuses, which is the safe direction.
  const target = raw.split(MAILBOX_PATH_SEPARATOR).map(normalizeMailboxSegment).join(MAILBOX_PATH_SEPARATOR).toLowerCase();
  return mailboxes.filter(mb => mb && mb !== idMatch && (
    (typeof mb.role === 'string' && mb.role.toLowerCase() === lower) ||
    normalizeMailboxSegment(mb.name).toLowerCase() === lower ||
    paths.get(mb.id)?.toLowerCase() === target
  ));
}

// Throwing wrapper over findMailboxExact for the single-mailbox callers. Each failure shape
// gets its OWN message.
export function resolveMailbox(mailboxes: any[], input: string): any {
  const match = findMailboxExact(mailboxes, input);
  if (match && 'mailbox' in match) return match.mailbox;
  const raw = String(input).trim();
  if (match && 'ambiguous' in match) {
    throw new InvalidInputError(
      match.nameVsPath
        ? formatMailboxNameVsPath(raw, match.candidates)
        : formatMailboxAmbiguous(raw, match.candidates),
    );
  }
  if (match && 'unwalkable' in match) {
    throw new InvalidInputError(formatMailboxUnwalkable(raw, match.id));
  }
  throw new InvalidInputError(formatMailboxNotFound(raw, mailboxes || []));
}

/**
 * Whether a mailbox argument that SCOPES a read was supplied. Absent (undefined/null) means
 * every mailbox; a blank value is refused, naming the parameter, because reading it as absent
 * would silently widen the read to the whole account.
 */
export function scopingMailboxGiven(input: unknown, paramName: string, omitMeans: string): boolean {
  if (input === undefined || input === null) return false;
  if (String(input).trim() === '') {
    throw new InvalidInputError(`${paramName} cannot be blank; omit it to ${omitMeans}.`);
  }
  return true;
}

// Find a mailbox by EXACT role (case-insensitive). A USABLE id is part of the match:
// every caller reads `.id` straight away, and a missing one becomes the literal
// "undefined" in a silently corrupt write.
export function findByExactRole(mailboxes: any[], role: string): any | undefined {
  const target = role.toLowerCase();
  return (mailboxes || []).find(mb =>
    mb && typeof mb.role === 'string' && mb.role.toLowerCase() === target
    && typeof mb.id === 'string' && !!mb.id
  );
}

// Resolve an optional mailbox input to an id; absent means no filter, blank is refused. Pass
// `mailboxes` to avoid a second fetch.
export async function resolveMailboxId(jmap: MailboxResolveClient, input?: string, mailboxes?: any[]): Promise<string | undefined> {
  if (!scopingMailboxGiven(input, 'mailbox', 'read every mailbox')) return undefined;
  const list = mailboxes ?? await jmap.getMailboxes();
  return resolveMailbox(list, input!).id;
}

// Resolve an ARRAY of mailbox inputs exactly (findMailboxExact), for the label arrays and
// search_emails' scope arrays (#50, #27, #26).
//
// Collects EVERY failure, each in its own bucket, so one retry fixes them all and an
// ambiguity is never reported as a typo.
//
// All-or-nothing: a dropped scope entry would silently widen a search, a dropped label
// half-apply a write. Duplicates are NOT collapsed here (the label patch keys by id; the
// scope arrays de-duplicate at their call site). A real id absent from the live list is
// rejected, an accepted residual (docs/security-model.md).
export async function resolveMailboxIdList(jmap: MailboxResolveClient, inputs: string[], mailboxList?: any[]): Promise<string[]> {
  const mailboxes = mailboxList ?? await jmap.getMailboxes();
  const resolved: string[] = [];
  const failures: MailboxResolutionFailures = { notFound: [], ambiguous: [], nameVsPath: [], unwalkable: [] };
  for (const input of inputs) {
    const match = findMailboxExact(mailboxes, input);
    const raw = String(input).trim();
    if (match && 'mailbox' in match) resolved.push(match.mailbox.id);
    else if (match && 'ambiguous' in match) {
      const bucket = match.nameVsPath ? failures.nameVsPath : failures.ambiguous;
      bucket.push({ input: raw, candidates: match.candidates });
    }
    else if (match && 'unwalkable' in match) failures.unwalkable.push({ input: raw, id: match.id });
    else failures.notFound.push(raw);
  }
  const failed = failures.notFound.length + failures.ambiguous.length
    + failures.nameVsPath.length + failures.unwalkable.length;
  if (failed > 0) {
    if (failures.notFound.length === failed) {
      throw new InvalidInputError(formatMailboxesNotFound(failures.notFound, mailboxes || []));
    }
    throw new InvalidInputError(formatMailboxesNotResolved(failures, mailboxes || []));
  }
  return resolved;
}
