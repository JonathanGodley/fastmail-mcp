import { resolveConfiguredTimezone, resolveUsableTimezone, etcGmtOffsetNote } from './coerce.js';

export function findEnvValue(keys: string[]): { value?: string; key?: string; wasPlaceholder: boolean } {
  const isPlaceholder = (val: string) => /\$\{[^}]+\}/.test(val.trim());
  for (const key of keys) {
    const raw = process.env[key];
    if (typeof raw === 'string' && raw.trim().length > 0) {
      if (isPlaceholder(raw)) {
        return { value: undefined, key, wasPlaceholder: true };
      }
      return { value: raw.trim(), key, wasPlaceholder: false };
    }
  }
  return { value: undefined, key: undefined, wasPlaceholder: false };
}

export function getDownloadDir(): string | undefined {
  return findEnvValue([
    'FASTMAIL_DOWNLOAD_DIR',
    'USER_CONFIG_FASTMAIL_DOWNLOAD_DIR',
    'USER_CONFIG_fastmail_download_dir',
    'fastmail_download_dir',
  ]).value;
}

// The directory attachable files must live within, for outgoing-attachment sending.
// Resolved independently of the download dir (a shared value re-opens a download->
// upload round-trip; that's the operator's explicit choice, not a default). No default
// and no auto-create: an unset value leaves the capability disabled. Blank collapses to
// undefined via findEnvValue, so FASTMAIL_ATTACH_DIR="" can't resolve to cwd.
export function getAttachDir(): string | undefined {
  return findEnvValue([
    'FASTMAIL_ATTACH_DIR',
    'USER_CONFIG_FASTMAIL_ATTACH_DIR',
    'USER_CONFIG_fastmail_attach_dir',
    'fastmail_attach_dir',
  ]).value;
}

// Opt-in for attaching content that is ALREADY in the account — an `attachments` item
// naming a blobId, or a part of an existing message. Separate from FASTMAIL_ATTACH_DIR
// because it crosses a different boundary: nothing is read off local disk, so the
// local-disk opt-in has nothing to say about it (see docs/security-model.md).
//
// Parsed STRICTLY: only "true" or "1" enable it. A truthy-string test would read
// FASTMAIL_ALLOW_BLOB_ATTACH="false" as ON — and "false" is exactly what the DXT checkbox
// (manifest.json `fastmail_allow_blob_attach`) sends when unchecked. Resolved through the
// four-name fallback, unlike the base-URL kill switch, so a host that only forwards
// USER_CONFIG_* spellings can still set it.
export function getAllowBlobAttach(): boolean {
  const info = findEnvValue([
    'FASTMAIL_ALLOW_BLOB_ATTACH',
    'USER_CONFIG_FASTMAIL_ALLOW_BLOB_ATTACH',
    'USER_CONFIG_fastmail_allow_blob_attach',
    'fastmail_allow_blob_attach',
  ]);
  return info.value === 'true' || info.value === '1';
}

export function getTimezone(): string | undefined {
  return findEnvValue([
    'FASTMAIL_TIMEZONE',
    'USER_CONFIG_FASTMAIL_TIMEZONE',
    'USER_CONFIG_fastmail_timezone',
    'fastmail_timezone',
  ]).value;
}

// The zone in force for calendar reads, so the descriptions can say "no timeZone means THIS
// zone". Reads the environment directly, not `setDefaultTimezone`'s stored value: TOOLS is
// built at module load, before runServer calls `setDefaultTimezone`. Resolved as runServer
// resolves it; where that throws, runServer exits before any client reads a description, and
// the fallback only keeps this module importable.
export const CONFIGURED_TIMEZONE = (() => {
  let zone: string;
  try {
    zone = resolveConfiguredTimezone(getTimezone()).zone;
  } catch {
    zone = resolveUsableTimezone(getTimezone());
  }
  return `${zone}${etcGmtOffsetNote(zone)}`;
})();
