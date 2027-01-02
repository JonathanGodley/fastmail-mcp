import { lstat, mkdir, open, realpath, stat } from 'fs/promises';
import type { FileHandle } from 'fs/promises';
import { homedir } from 'os';
import { basename, dirname, join, normalize, resolve, sep } from 'path';
import { echoPath, PathAccessError } from './coerce.js';

// True if `child` is `parent` itself or nested beneath it. The read guard folds case on
// Win32 (NTFS folds case, so a case-sensitive compare is bypassable); the write guard
// stays byte-exact.
function isPathContained(child: string, parent: string, caseInsensitive: boolean): boolean {
  let c = child, p = parent;
  if (caseInsensitive) { c = c.toLowerCase(); p = p.toLowerCase(); }
  return c === p || c.startsWith(p + sep);
}

// Shared lexical pre-check: resolve `inputPath` against `allowedDir`, reject null bytes,
// and verify lexical containment. Only the cheap first gate: the canonical (realpath)
// re-verification is the caller's job.
function lexicalContainedPath(inputPath: string, allowedDir: string, caseInsensitive: boolean): string {
  const resolved = resolve(allowedDir, normalize(inputPath));
  if (resolved.includes('\0')) {
    throw new PathAccessError('path contains null bytes');
  }
  if (!isPathContained(resolved, allowedDir, caseInsensitive)) {
    // Nothing upstream rejects a line separator in a path or bounds one, so it goes through
    // `echoPath` inside `"…"` (docs/conventions.md, untrusted values in prose).
    throw new PathAccessError(`path must be within "${echoPath(allowedDir)}". Received: "${echoPath(inputPath)}"`);
  }
  return resolved;
}

// Reject Windows path forms that can dodge the lexical containment compare. Applied
// to the raw input on every platform: these shapes are never a legitimate attachment
// path, and resolving them first would mask the escape. (Device namespaces and UNC
// roots jump outside the drive-relative root; a drive-relative `C:foo` resolves
// against the drive's own CWD; a `:` past the drive names an NTFS alternate data
// stream; a `~` segment can be an 8.3 short name aliasing a long name past the compare.)
function rejectWindowsPathEscapes(input: string): void {
  if (/^\\\\[?.]\\/.test(input)) {
    throw new PathAccessError('path uses a Windows device namespace (\\\\?\\ or \\\\.\\), which is not allowed.');
  }
  if (/^(\\\\|\/\/)/.test(input)) {
    throw new PathAccessError('path is a UNC network path, which is not allowed.');
  }
  if (/^[A-Za-z]:(?![\\/])/.test(input)) {
    throw new PathAccessError('path is drive-relative (e.g. C:foo); use an absolute path or a name under the attach directory.');
  }
  // Strip a leading drive letter's own colon before scanning for a stream colon.
  if (input.replace(/^[A-Za-z]:/, '').includes(':')) {
    throw new PathAccessError("path contains a ':' (NTFS alternate data stream), which is not allowed.");
  }
  // Tilde followed by a digit specifically, so `report~final.pdf` is NOT rejected.
  if (/~\d/.test(input)) {
    throw new PathAccessError("path contains an 8.3 short-name segment (e.g. PROGRA~1), which is not allowed; use the full name.");
  }
}

export const DEFAULT_DOWNLOADS_DIR = resolve(homedir(), 'Downloads', 'fastmail-mcp');

export function validateSavePath(savePath: string, downloadDir?: string): string {
  const allowedDir = downloadDir ? resolve(normalize(downloadDir)) : DEFAULT_DOWNLOADS_DIR;
  // Relative paths resolve against the allowed dir, not the unpredictable cwd; the
  // containment check is the boundary. Case-sensitive on the write side, unlike the read
  // guard (docs/security-model.md).
  return lexicalContainedPath(savePath, allowedDir, false);
}

/**
 * Symlink-safe canonicalization of a save path. Walks up to the longest
 * existing ancestor, realpaths it, and verifies it lives under the canonical
 * allowed directory. Refuses to overwrite an existing symlink at the target.
 *
 * Returns the canonical path that is safe to write to. Throws on escape.
 */
export async function safeWritePath(savePath: string, downloadDir?: string): Promise<string> {
  const lexical = validateSavePath(savePath, downloadDir);
  const allowedDir = downloadDir ? resolve(normalize(downloadDir)) : DEFAULT_DOWNLOADS_DIR;

  // Ensure allowed dir exists so realpath can resolve it.
  await mkdir(allowedDir, { recursive: true });
  const canonicalAllowed = await realpath(allowedDir);

  // Walk up from the target until we find an existing ancestor.
  let ancestor = dirname(lexical);
  const missingSegments: string[] = [];
  while (true) {
    try {
      await stat(ancestor);
      break;
    } catch (e: any) {
      if (e.code !== 'ENOENT') throw e;
      missingSegments.unshift(basename(ancestor));
      const parent = dirname(ancestor);
      if (parent === ancestor) {
        throw new PathAccessError(`Could not find an existing ancestor for path: "${echoPath(lexical)}"`);
      }
      ancestor = parent;
    }
  }

  // Canonicalize the existing ancestor — this is what catches symlink escapes.
  const canonicalAncestor = await realpath(ancestor);
  if (canonicalAncestor !== canonicalAllowed && !canonicalAncestor.startsWith(canonicalAllowed + sep)) {
    throw new PathAccessError(
      `path resolves to "${echoPath(canonicalAncestor)}" which is outside the allowed directory "${echoPath(canonicalAllowed)}". ` +
      `Refusing to follow symlink escape.`,
    );
  }

  const safePath = join(canonicalAncestor, ...missingSegments, basename(lexical));

  // If a symlink already exists at the target, refuse — writing through it
  // would still escape the allowed directory.
  try {
    const lst = await lstat(safePath);
    if (lst.isSymbolicLink()) {
      throw new PathAccessError(`Refusing to overwrite an existing symlink at the target: "${echoPath(safePath)}"`);
    }
  } catch (e: any) {
    if (e.code !== 'ENOENT') throw e;
  }

  return safePath;
}

/**
 * Read-shaped, handle-based path confinement for the attachment-send capability.
 * Distinct from the write-shaped safeWritePath (which mkdir -p's the root and walks
 * MISSING segments) — a read creates nothing and must validate the OPEN file:
 *
 *  - attachDir undefined → throw the opt-in error BEFORE any fs syscall (the hard
 *    gate; an exfiltration capability stays disabled until the operator sets the var);
 *  - reject the Windows escape shapes and lexically contain the path (case-insensitively
 *    on Win32) against the resolved root;
 *  - open(path,'r') ONCE, then fstat the handle (require a regular file) and realpath
 *    the FULL target (not an ancestor), re-verifying canonical containment. The caller
 *    reads from the returned handle, so the bytes uploaded are the bytes of the file we
 *    validated — TOCTOU is narrowed, not eliminated (see docs/security-model.md).
 *
 * Returns the open handle and its size; the CALLER must close the handle.
 */
export async function safeReadPath(inputPath: string, attachDir: string | undefined): Promise<{ handle: FileHandle; size: number }> {
  if (!attachDir) {
    throw new PathAccessError(
      'Sending attachments is disabled. Set FASTMAIL_ATTACH_DIR to the directory attachable files live in, then restart the server to enable it.'
    );
  }

  rejectWindowsPathEscapes(inputPath);

  const allowedDir = resolve(normalize(attachDir));
  const caseInsensitive = process.platform === 'win32';
  const lexical = lexicalContainedPath(inputPath, allowedDir, caseInsensitive);

  // The attach root itself must exist — a missing root is a config error, reported
  // distinctly from the opt-in gate above (not a raw realpath ENOENT).
  let canonicalAllowed: string;
  try {
    canonicalAllowed = await realpath(allowedDir);
  } catch (e: any) {
    if (e.code === 'ENOENT') {
      // Operator-set, but echoed by the same rule as the caller's path beside it.
      throw new PathAccessError(`FASTMAIL_ATTACH_DIR ("${echoPath(allowedDir)}") does not exist. Create it or fix the path, then restart.`);
    }
    throw e;
  }

  let handle: FileHandle;
  try {
    handle = await open(lexical, 'r');
  } catch (e: any) {
    if (e.code === 'ENOENT') {
      throw new PathAccessError(`File not found: "${echoPath(inputPath)}" (resolved under "${echoPath(allowedDir)}").`);
    }
    // Not a duplicate of isFile() below, which is the real guard (Windows open() succeeds
    // on a directory; FIFOs and devices raise no EISDIR). This only translates the POSIX
    // errno so a raw error does not escape.
    if (e.code === 'EISDIR') {
      throw new PathAccessError(`Not a regular file: "${echoPath(inputPath)}".`);
    }
    throw e;
  }

  try {
    const st = await handle.stat();
    if (!st.isFile()) {
      throw new PathAccessError(`Not a regular file: "${echoPath(inputPath)}".`);
    }
    // Re-verify against the canonical full target — this catches a symlinked leaf or
    // an intermediate-dir symlink that escapes the root.
    const canonicalTarget = await realpath(lexical);
    if (!isPathContained(canonicalTarget, canonicalAllowed, caseInsensitive)) {
      throw new PathAccessError(
        `path resolves to "${echoPath(canonicalTarget)}" which is outside the allowed directory "${echoPath(canonicalAllowed)}". Refusing to follow symlink escape.`
      );
    }
    return { handle, size: st.size };
  } catch (e) {
    await handle.close().catch(() => {});
    throw e;
  }
}
