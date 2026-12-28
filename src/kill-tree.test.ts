/** Tests for scripts/kill-tree.mjs. No real process is killed: each test injects the kill. */

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { killTree, type KillTreeOptions } from '../scripts/kill-tree.mjs';

const ROOT = 100;
const running = { pid: ROOT, exitCode: null, signalCode: null };

/** Windows, with a taskkill that exits `status` and leaves the root running or not. */
function windows(status: number | null, rootSurvives: boolean, stderr = '', error?: Error) {
  const killed: number[] = [];
  const options: KillTreeOptions = {
    platform: 'win32',
    taskkill: (pid) => { killed.push(pid); return { status, stdout: '', stderr, error }; },
    isRunning: (pid) => { assert.equal(pid, ROOT); return rootSurvives; },
  };
  return { options, killed };
}

test('a kill that exits 255 with nothing left running is not a failure', () => {
  const w = windows(255, false, 'ERROR: no running instance of the task');
  assert.equal(killTree(running, w.options), null);
  assert.deepEqual(w.killed, [ROOT]);
});

test('a kill that exits 128 with the root gone is not a failure', () => {
  assert.equal(killTree(running, windows(128, false, 'not found').options), null);
});

test('a kill that exits 0 is not a failure', () => {
  assert.equal(killTree(running, windows(0, false).options), null);
});

test('a root still running after a non-zero exit is a failure quoting taskkill, whatever the code', () => {
  for (const status of [1, 128, 255]) {
    assert.equal(killTree(running, windows(status, true, 'ERROR: Access is denied.\r\n').options),
      `taskkill /pid 100 exited ${status}: ERROR: Access is denied.`);
  }
});

test('a taskkill that cannot start is a failure naming the error', () => {
  const w = windows(null, true, '', new Error('spawnSync taskkill ENOENT'));
  assert.equal(killTree(running, w.options), 'taskkill failed: spawnSync taskkill ENOENT');
});

test('a child that has already exited is not killed, since its pid may be another process by now', () => {
  const w = windows(1, true);
  assert.equal(killTree({ ...running, exitCode: 0 }, w.options), null);
  assert.equal(killTree({ ...running, signalCode: 'SIGTERM' }, w.options), null);
  assert.deepEqual(w.killed, []);
});

test('off Windows the process group is killed, and only a group that is already gone is not a failure', (t) => {
  let code: string | null = null;
  const kill = t.mock.method(process, 'kill', () => {
    if (code) throw Object.assign(new Error('x'), { code });
    return true;
  });
  const linux = { platform: 'linux' } as const;
  assert.equal(killTree(running, linux), null);
  assert.deepEqual(kill.mock.calls[0].arguments, [-ROOT, 'SIGKILL']);
  code = 'ESRCH';
  assert.equal(killTree(running, linux), null);
  code = 'EPERM';
  assert.equal(killTree(running, linux), 'kill of process group 100 failed: EPERM');
  assert.equal(killTree({ ...running, exitCode: 0 }, linux), null);
  assert.equal(kill.mock.callCount(), 3);
});
