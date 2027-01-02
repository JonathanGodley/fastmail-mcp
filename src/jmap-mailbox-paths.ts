// The bound on how far a parent chain is followed, so a corrupt chain terminates. Hitting it
// is REPORTED as unwalkable, never truncated into "not found". A legitimate chain deeper
// than this would be reported too, which is the safe direction to be wrong in.
export const MAILBOX_PATH_SEPARATOR = '/';
const MAILBOX_PARENT_CHAIN_CAP = 100;

// The ONE normalisation a path segment gets, applied on BOTH sides of every comparison, or
// a path the server emits fails to resolve when pasted back. '' means "no path", never an
// empty segment.
export function normalizeMailboxSegment(name: unknown): string {
  return typeof name === 'string' ? name.trim() : '';
}

// Root-anchored path for every mailbox in the list, keyed by id ("Archive/2026/Receipts").
//
// A mailbox whose chain never reaches the root within the cap, or passes a blank name, gets
// NO path and is reported in `unpathable`: a partial string would look root-anchored and
// could match a different mailbox's real path.
//
// Shared by list_mailboxes' `path` column and the resolver, so output and input describe
// the same tree. Deliberately NOT memoised: it is one pass over tens of mailboxes, and a
// cache would depend on no caller mutating its list.
export function buildMailboxPathMap(mailboxes: any[]): { paths: Map<string, string>; unpathable: string[] } {
  const list = (mailboxes || []).filter(mb => mb && typeof mb.id === 'string');
  const byId = new Map<string, any>(list.map(mb => [mb.id as string, mb]));
  const paths = new Map<string, string>();
  const unpathable: string[] = [];
  for (const mb of list) {
    const segments: string[] = [];
    let cursor: any = mb;
    let rooted = false;
    for (let depth = 0; depth < MAILBOX_PARENT_CHAIN_CAP; depth++) {
      const segment = normalizeMailboxSegment(cursor.name);
      if (segment === '') break;
      segments.unshift(segment);
      if (!cursor.parentId) { rooted = true; break; }
      const parent = byId.get(cursor.parentId);
      if (!parent) break;
      cursor = parent;
    }
    if (rooted) paths.set(mb.id, segments.join(MAILBOX_PATH_SEPARATOR));
    else unpathable.push(mb.id);
  }
  return { paths, unpathable };
}

// The handle a not-found/ambiguity message offers for one mailbox: its path, else its id.
// Never its bare name, which is what the caller just had rejected as ambiguous.
export function mailboxLabel(mb: any, paths: Map<string, string>): string {
  return paths.get(mb?.id) ?? String(mb?.id);
}
