// Killing a test run means killing its whole process tree. tsx runs the tests in a child node
// process of its own, and `node --test` runs each file in a further child, so killing the
// process this module spawned leaves the rest running and holding its pipes. Off Windows the
// child is spawned leading its own process group (`spawn(..., { detached: DETACHED })`) and
// the group is killed; on Windows taskkill /T kills the tree.

import { spawnSync } from 'node:child_process';

export const DETACHED = process.platform !== 'win32';

// Returns why the kill failed, or null. A tree that is already gone is not a failure. On Windows
// a kill that exits non-zero is checked: the root, and the processes taskkill's output names, must
// be gone. A descendant it did not name is not checked, because listing the process tree takes
// seconds, and far longer on a loaded machine.
export function killTree(child, { platform = process.platform, taskkill = runTaskkill, isRunning = probe } = {}) {
  if (child.exitCode !== null || child.signalCode !== null) return null;
  if (platform !== 'win32') {
    try {
      process.kill(-child.pid, 'SIGKILL');
    } catch (e) {
      if (e.code !== 'ESRCH') return `kill of process group ${child.pid} failed: ${e.code ?? e.message}`;
    }
    return null;
  }
  if (child.pid === undefined) return null; // never started
  const r = taskkill(child.pid);
  // taskkill also exits non-zero when a process it was about to kill had already gone.
  if (r.status === 0 || ![child.pid, ...namedPids(r)].some((pid) => isRunning(pid))) return null;
  if (r.error) return `taskkill failed: ${r.error.message}`;
  return `taskkill /pid ${child.pid} exited ${r.status}: ${(r.stderr || r.stdout).trim()}`;
}

// taskkill names each process with its parent, so the root's line names this process.
function namedPids({ stdout, stderr }) {
  return [...`${stdout}\n${stderr}`.matchAll(/PID (\d+)/g)].map((m) => Number(m[1])).filter((pid) => pid !== process.pid);
}

function runTaskkill(pid) {
  return spawnSync('taskkill', ['/pid', String(pid), '/T', '/F'], { encoding: 'utf8' });
}

function probe(pid) {
  try {
    process.kill(pid, 0);
    return true;
  } catch (e) {
    return e.code !== 'ESRCH';
  }
}
