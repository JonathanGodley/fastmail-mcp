// What keeps a local test run from taking the whole machine. Several runs often go at once on
// one desktop (parallel sessions, each with its own agents), and one run at Node's default of
// a test file per core, less one, measured 38% of a 12-thread machine on its own.
//
// Neither applies when CI is set: a runner has nothing else to keep responsive.

import os from 'node:os';

/** Test files a local run has in progress at once. */
export const LOCAL_TEST_FILES = 4;

/**
 * The arguments that cap a run at LOCAL_TEST_FILES files at once: none when CI is set, when
 * the caller passed --test-concurrency, or when Node's own default is already that low.
 */
export function concurrencyArgs({ args, ci, cores }) {
  if (ci || args.some((a) => a === '--test-concurrency' || a.startsWith('--test-concurrency='))) return [];
  return cores - 1 > LOCAL_TEST_FILES ? [`--test-concurrency=${LOCAL_TEST_FILES}`] : [];
}

/**
 * Puts this process below normal priority, which every process it starts afterwards inherits,
 * so other programs get the processor first. The run's total work is unchanged. Returns
 * whether it was done.
 */
export function yieldToOtherPrograms({ ci }) {
  if (ci) return false;
  try {
    os.setPriority(os.constants.priority.PRIORITY_BELOW_NORMAL);
    return true;
  } catch {
    return false;
  }
}
