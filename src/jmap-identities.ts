import { describeUntrusted } from './coerce.js';
import { defaultIdentity, identityFor } from './identity.js';
import type { JmapClientMembers } from './jmap-client-members.js';
import type { JmapRequest } from './jmap-protocol.js';

export type IdentitiesClient = Pick<JmapClientMembers, 'getSession' | 'makeRequest' | 'getListResult' | 'getIdentities'>;

// ---- Wildcard identities are not addresses (#160) ----
//
// A WILDCARD identity's `email` is the pattern `*@domain`, not an address. `matchesIdentity`
// (src/identity.ts) honours it for any concrete address in the domain, and that is correct.
// What the pattern must never be is a `from` VALUE: it is a valid addr-spec, so nothing
// downstream rejects it, and a recipient would see a literal asterisk as the sender.
//
// It reaches that position three ways, each with its own refusal:
//
//   PASSED BY THE CALLER as `from` (rejectWildcardFromValue), checked before any identity
//     match, because matchesIdentity's equality test would read it as verified.
//   SELECTED as the identity's own `email` when no `from` was supplied
//     (rejectWildcardIdentityFrom).
//   ALREADY STORED on a draft: refused by the send path.
//
// WHAT A DRAFT ALREADY STORES IS RE-WRITTEN UNCHANGED on edit, pattern included: refusing it
// would block the very edit that fixes it. The send path is where a stored pattern is caught.
export function isWildcardIdentityEmail(email: unknown): boolean {
  return typeof email === 'string' && email.startsWith('*@');
}

/** The refusal both draft-WRITE paths raise, so they read as one rule. */
export function rejectWildcardIdentityFrom(identityEmail: string): string {
  return `The default sending identity is the wildcard pattern "${describeUntrusted(identityEmail)}", not an address. ` +
    'Pass from with a concrete address in that domain.';
}

/**
 * The refusal both draft-WRITE paths raise for a `from` the CALLER passed whose address half
 * is the pattern itself. A separate sentence from `rejectWildcardIdentityFrom`, whose fix
 * ("pass from") would read as nonsense to a caller who did. Echoes the address HALF only, so
 * the display name does not blur which half to fix.
 */
export function rejectWildcardFromValue(fromAddress: string): string {
  return `The from address "${describeUntrusted(fromAddress)}" is a wildcard identity's pattern, not an address. ` +
    'A from needs a concrete address in that domain; the wildcard identity still verifies it and still supplies its signature.';
}

export const REJECT_UNVERIFIED_FROM =
  'From address is not verified for sending. Choose one of your verified identities.';

/**
 * createDraft's refusal of a caller `from` address half, in its order (the pattern before the
 * identity match), for a compose handler that has to raise it earlier. Undefined when valid.
 */
export function rejectFromAddress(identities: any[], fromAddress: string): string | undefined {
  if (isWildcardIdentityEmail(fromAddress)) return rejectWildcardFromValue(fromAddress);
  return identityFor(identities, fromAddress)
    ? undefined
    : REJECT_UNVERIFIED_FROM;
}

export async function getIdentities(jmap: IdentitiesClient): Promise<any[]> {
  const session = await jmap.getSession();

  // No `properties` filter: omitted means every property (RFC 8620 section 5.1), which
  // is what raw/verbose output relies on (#33). Naming them would narrow it.
  const request: JmapRequest = {
    using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:submission'],
    methodCalls: [
      ['Identity/get', {
        accountId: session.accountId
      }, 'identities']
    ]
  };

  const response = await jmap.makeRequest(request);
  return jmap.getListResult(response, 0);
}

export async function getDefaultIdentity(jmap: IdentitiesClient): Promise<any> {
  const identities = await jmap.getIdentities();
  
  return defaultIdentity(identities);
}
