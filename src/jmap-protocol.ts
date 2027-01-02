import type { RelativeDateResolution } from './coerce.js';

export interface JmapSession {
  apiUrl: string;
  accountId: string;
  capabilities: Record<string, any>;
  downloadUrl?: string;
  uploadUrl?: string;
  /**
   * Per-capability primary account ids. `accountId` above is the mail account; a non-mail
   * capability (contacts in particular) can be a DIFFERENT account, so read it from here.
   */
  primaryAccounts?: Record<string, string>;
  /** The account's login (RFC 8620 section 2), the From of a memo; any string, or absent. */
  username?: string;
}

export interface JmapRequest {
  using: string[];
  methodCalls: [string, any, string][];
}

export interface JmapResponse {
  methodResponses: Array<[string, any, string]>;
  sessionState: string;
}

export interface QueryResult<T = any> {
  items: T[];
  total?: number;
  // The 0-based index the server actually served (RFC 8620 section 5.5), falling back to
  // the one asked for. Describes the QUERY, not a message, so it is never serialized into
  // the JSON body on either path.
  position?: number;
  // Out-of-band metadata for the default Trash/Spam exclusion, for the handlers' trailing
  // note. NEVER serialized into the JSON body or the raw path. `hidden:null` = the count
  // could not be computed (emit the fail-closed note).
  exclusion?: {
    hidden: number | null;
    excludedRoles: string[];   // roles actually excluded (note fires iff hidden>0)
    unresolvedRoles: string[]; // roles intended-but-NOT-excluded (fail-loud note)
  };
  // Out of band like `exclusion`: rendered as a trailing note, never in the JSON.
  relativeDates?: RelativeDateResolution[];
}
