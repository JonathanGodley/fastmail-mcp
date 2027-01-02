import { McpError, ErrorCode } from '@modelcontextprotocol/sdk/types.js';
import { FastmailConfig, FastmailAuth } from './auth.js';
import { JmapClient } from './jmap-client.js';
import { ContactsCalendarClient } from './contacts-calendar.js';
import { CalDAVCalendarClient } from './caldav-client.js';
import { registerSecret } from './coerce.js';
import { WebSessionTransport } from './snooze.js';
import { getBasicAuthHeaders } from 'tsdav';
import { findEnvValue } from './index-env.js';

let jmapClient: JmapClient | null = null;
let contactsCalendarClient: ContactsCalendarClient | null = null;
let caldavClient: CalDAVCalendarClient | null = null;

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

export function initializeClient(): JmapClient {
  if (jmapClient) {
    return jmapClient;
  }

  const auth = new FastmailAuth(getAuthConfig());
  jmapClient = new JmapClient(auth);
  return jmapClient;
}

let snoozeTransport: WebSessionTransport | null = null;

export function initializeSnoozeTransport(): WebSessionTransport {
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

export function initializeContactsCalendarClient(): ContactsCalendarClient {
  if (contactsCalendarClient) {
    return contactsCalendarClient;
  }

  const auth = new FastmailAuth(getAuthConfig());
  contactsCalendarClient = new ContactsCalendarClient(auth);
  return contactsCalendarClient;
}

export function initializeCalDAVClient(): CalDAVCalendarClient | null {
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

export function requireCalDAVClient(): CalDAVCalendarClient {
  const client = initializeCalDAVClient();
  if (!client) {
    throw new McpError(ErrorCode.InvalidRequest, 'CalDAV not configured. Set FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD in the environment or in ~/.fastmail-mcp/.env.');
  }
  return client;
}
