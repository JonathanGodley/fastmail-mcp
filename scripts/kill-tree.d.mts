// Types for kill-tree.mjs. Hand-written: keep in step with its exports.

import type { ChildProcess } from 'node:child_process';

/** Whether a run is spawned leading its own process group, which is how it is killed off Windows. */
export declare const DETACHED: boolean;

/** Replaceable in a test. `taskkill` and `isRunning` are used on Windows only. */
export interface KillTreeOptions {
  platform?: NodeJS.Platform;
  taskkill?: (pid: number) => { status: number | null; stdout: string; stderr: string; error?: Error };
  isRunning?: (pid: number) => boolean;
}

/** Kills `child` and every process under it. Returns why the kill failed, or null. */
export declare function killTree(
  child: Pick<ChildProcess, 'pid' | 'exitCode' | 'signalCode'>, options?: KillTreeOptions,
): string | null;
