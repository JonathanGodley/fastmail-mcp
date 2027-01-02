export interface MailboxInfo {
  name: string;
  // The stable JMAP role (lowercased), or null for a custom folder/label.
  role: string | null;
}

// Build an id -> {name, role} lookup from a Mailbox/get list (#10, #49). A mailbox with no
// string `name` is left out, so its id surfaces later as unresolved.
//
// Deliberately NO root-anchored path: that would widen the cheap ['id','name','role']
// projection on every list/search page. Paths belong to the mailbox surface.
export function buildMailboxInfoMap(mailboxes: any[]): Map<string, MailboxInfo> {
  const map = new Map<string, MailboxInfo>();
  for (const mb of mailboxes || []) {
    if (mb && mb.id && typeof mb.name === 'string') {
      const role = typeof mb.role === 'string' && mb.role ? mb.role.toLowerCase() : null;
      map.set(mb.id, { name: mb.name, role });
    }
  }
  return map;
}

// Attach the resolved mailbox/label location onto each raw email as NON-enumerable
// properties (`_mailboxNames`, `_mailboxRoles`, `_unresolvedMailboxIds`), so the raw:true
// paths' JSON.stringify omits them while simplifyEmail can still read them.
//
// NEVER-SILENT, NON-THROWING resolution (#53). A resolved id contributes its name (and
// role, if any); an unresolved id goes to `_unresolvedMailboxIds`. A promised location is
// never silently dropped, and a name is never fabricated.
//
// WHY not throw, and WHY not silently omit (do not "fix" this back to either):
//   - An unresolved id is rare and benign: a just-created folder, a race with the
//     separately-fetched mailbox list, or a mailbox with no `name`. Role mailboxes always
//     resolve. Throwing would fail a whole list/search page over one such id.
//   - Silently omitting the id would drop a promised field with no trace (#53).
// A genuine Mailbox/get `error` response still throws via the callers' catches; that is
// not this path.
//
// Each property is attached only when non-empty. `roles` and `mailboxes` are INDEPENDENT
// sets, not parallel arrays: a custom folder contributes a name but no role.
export function attachMailboxInfo(emails: any[], map: Map<string, MailboxInfo>): void {
  for (const email of emails || []) {
    if (!email || !email.mailboxIds) continue;
    const ids = Object.keys(email.mailboxIds);
    if (ids.length === 0) continue;
    const names: string[] = [];
    const roles: string[] = [];
    const unresolved: string[] = [];
    for (const id of ids) {
      const info = map.get(id);
      if (info) {
        names.push(info.name);
        if (info.role) roles.push(info.role);
      } else {
        unresolved.push(id);
      }
    }
    if (names.length > 0) {
      Object.defineProperty(email, '_mailboxNames', { value: names, enumerable: false, configurable: true });
    }
    if (roles.length > 0) {
      Object.defineProperty(email, '_mailboxRoles', { value: roles, enumerable: false, configurable: true });
    }
    if (unresolved.length > 0) {
      Object.defineProperty(email, '_unresolvedMailboxIds', { value: unresolved, enumerable: false, configurable: true });
    }
  }
}
