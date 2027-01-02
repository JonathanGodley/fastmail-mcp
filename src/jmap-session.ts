import type { JmapClientMembers } from './jmap-client-members.js';
import type { JmapRequest, JmapResponse, JmapSession } from './jmap-protocol.js';
import { validateFastmailUrl } from './url-validation.js';

export type SessionClient = Pick<JmapClientMembers, 'session' | 'auth' | 'getSession'>;

/**
 * Substitute `{placeholder}` slots in a JMAP session URL template (RFC 8620 §1.6.2 —
 * downloadUrl, uploadUrl) with values inserted LITERALLY.
 *
 * A string replacement would interpret `$&`, `` $` ``, `$1` and friends inside a value and
 * splice template text into the URL (a blobId of `` a$`b `` injects the template's prefix),
 * so the replacement is a FUNCTION. A SINGLE pass keeps a value that reads `{accountId}` from
 * becoming a slot. An unfilled slot is left visible rather than emptied.
 *
 * Callers still re-run `validateFastmailUrl` on the result.
 */
export function fillUrlTemplate(template: string, values: Record<string, string>): string {
  return template.replace(/\{[^{}]*\}/g, (slot) => (
    Object.prototype.hasOwnProperty.call(values, slot) ? values[slot] : slot
  ));
}

export async function getSession(jmap: SessionClient): Promise<JmapSession> {
  if (jmap.session) {
    return jmap.session;
  }

  const response = await fetch(jmap.auth.getSessionUrl(), {
    method: 'GET',
    headers: jmap.auth.getAuthHeaders(),
    // Never follow a redirect on a token-bearing request: the session URL is built from
    // the allowlist-validated base URL, so a 3xx could only point off-allowlist — the
    // bearer token would be replayed to an unvalidated host.
    redirect: 'error',
  });

  if (!response.ok) {
    throw new Error(`Failed to get session: ${response.statusText}`);
  }

  const sessionData = await response.json() as any;

  // Validate every URL the server hands us before we send the bearer token to it. The
  // templates' {placeholders} are stripped for parsing.
  const allowUnsafe = jmap.auth.getAllowUnsafe();
  const stripTemplate = (url: string) => url.replace(/\{[^}]+\}/g, 'x');
  if (typeof sessionData.apiUrl !== 'string') {
    throw new Error('Invalid session response: apiUrl missing');
  }
  validateFastmailUrl(sessionData.apiUrl, 'session.apiUrl', allowUnsafe);
  // Reject a present-but-non-string URL: validate and store must not diverge.
  if (sessionData.downloadUrl !== undefined) {
    if (typeof sessionData.downloadUrl !== 'string') {
      throw new Error('Invalid session response: downloadUrl is not a string');
    }
    validateFastmailUrl(stripTemplate(sessionData.downloadUrl), 'session.downloadUrl', allowUnsafe);
  }
  if (sessionData.uploadUrl !== undefined) {
    if (typeof sessionData.uploadUrl !== 'string') {
      throw new Error('Invalid session response: uploadUrl is not a string');
    }
    validateFastmailUrl(stripTemplate(sessionData.uploadUrl), 'session.uploadUrl', allowUnsafe);
  }

  jmap.session = {
    apiUrl: sessionData.apiUrl,
    accountId: sessionData.primaryAccounts?.['urn:ietf:params:jmap:mail']
      || sessionData.primaryAccounts?.['urn:ietf:params:jmap:core']
      || Object.keys(sessionData.accounts)[0],
    capabilities: sessionData.capabilities,
    downloadUrl: sessionData.downloadUrl,
    uploadUrl: sessionData.uploadUrl,
    primaryAccounts: sessionData.primaryAccounts,
    ...(typeof sessionData.username === 'string' ? { username: sessionData.username } : {}),
  };

  return jmap.session;
}

export async function makeRequest(jmap: SessionClient, request: JmapRequest): Promise<JmapResponse> {
  const session = await jmap.getSession();
  
  const response = await fetch(session.apiUrl, {
    method: 'POST',
    headers: jmap.auth.getAuthHeaders(),
    body: JSON.stringify(request),
    // As in getSession: a redirect would replay the token to an unvalidated host.
    redirect: 'error',
  });

  if (!response.ok) {
    throw new Error(`JMAP request failed: ${response.statusText}`);
  }

  const data = await response.json();
  if (!data || !Array.isArray(data.methodResponses)) {
    throw new Error('Invalid JMAP response: missing or malformed methodResponses');
  }
  return data as JmapResponse;
}
