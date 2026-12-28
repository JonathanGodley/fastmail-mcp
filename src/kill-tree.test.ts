/** Tests for scripts/kill-tree.mjs. No real taskkill runs: each test injects the kill. */

import { test } from 'node:test';
import assert from 'node:assert/strict';
import { spawn } from 'node:child_process';
import { once } from 'node:events';
import { killTree, type KillTreeOptions } from '../scripts/kill-tree.mjs';

const ROOT = 100;
const running = { pid: ROOT, exitCode: null, signalCode: null };

/** Windows, with a taskkill that exits `status` and leaves only the pids in `alive` running. */
function windows(status: number | null, alive: number[], stderr = '', error?: Error) {
  const killed: number[] = [];
  const options: KillTreeOptions = {
    platform: 'win32',
    taskkill: (pid) => { killed.push(pid); return { status, stdout: '', stderr, error }; },
    isRunning: (pid) => alive.includes(pid),
  };
  return { options, killed };
}
const refused = (pid: number, parent: number, reason: string) =>
  `ERROR: The process with PID ${pid} (child process of PID ${parent}) could not be terminated.\r\nReason: ${reason}\r\n`;

test('a kill that exits 255 with nothing left running is not a failure', () => {
  const w = windows(255, [], 'ERROR: no running instance of the task');
  assert.equal(killTree(running, w.options), null);
  assert.deepEqual(w.killed, [ROOT]);
});

test('a kill that exits 128 with the root gone is not a failure', () => {
  assert.equal(killTree(running, windows(128, [], 'not found').options), null);
});

test('a kill that exits 0 is not checked', () => {
  assert.equal(killTree(running, windows(0, [ROOT]).options), null);
});

test('a root still running after a non-zero exit is a failure quoting taskkill, whatever the code', () => {
  for (const status of [1, 128, 255]) {
    assert.equal(killTree(running, windows(status, [ROOT], 'ERROR: Access is denied.\r\n').options),
      `taskkill /pid 100 exited ${status}: ERROR: Access is denied.`);
  }
});

test('a process taskkill names that is still running is a failure though the root is gone', () => {
  const text = refused(102, 101, 'Access is denied.');
  assert.equal(killTree(running, windows(255, [102], text).options), `taskkill /pid 100 exited 255: ${text.trim()}`);
});

test('processes taskkill names that are all gone are not a failure', () => {
  assert.equal(killTree(running, windows(255, [], refused(102, 101, 'The operation attempted is not supported.')).options), null);
});

test('the parent taskkill names on the line for the root is this process, not a survivor', () => {
  const text = refused(ROOT, process.pid, 'There is no running instance of the task.');
  assert.equal(killTree(running, windows(255, [process.pid], text).options), null);
});

test('without an injected check, a running process is a survivor and an exited one is not', async () => {
  const options: KillTreeOptions = { platform: 'win32', taskkill: () => ({ status: 1, stdout: '', stderr: 'denied' }) };
  assert.equal(killTree({ ...running, pid: process.pid }, options), `taskkill /pid ${process.pid} exited 1: denied`);
  const child = spawn(process.execPath, ['-e', ''], { stdio: 'ignore' });
  await once(child, 'exit');
  assert.equal(killTree({ ...running, pid: child.pid }, options), null);
});

test('a taskkill that cannot start is a failure naming the error only if the root is running', () => {
  const error = new Error('spawnSync taskkill ENOENT');
  assert.equal(killTree(running, windows(null, [ROOT], '', error).options), 'taskkill failed: spawnSync taskkill ENOENT');
  assert.equal(killTree(running, windows(null, [], '', error).options), null);
});

test('a child that never started is not a failure, and nothing is killed', () => {
  const w = windows(1, [ROOT]);
  w.options.isRunning = () => true;
  assert.equal(killTree({ ...running, pid: undefined }, w.options), null);
  assert.deepEqual(w.killed, []);
});

test('a child that has already exited is not killed, since its pid may be another process by now', () => {
  const w = windows(1, [ROOT]);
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
