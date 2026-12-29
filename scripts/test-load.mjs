// What keeps a local test run from taking the whole machine. Several runs often go at once on
// one desktop (parallel sessions, each with its own agents), and one run at Node's default of
// a test file per core, less one, measured 38% of a 12-thread machine on its own.
//
// Neither applies when CI is set: a runner has nothing else to keep responsive.

import os from 'node:os';

/** Test files a local run has in progress at once. */
export const LOCAL_TEST_FILES = 4;

const OPTION = '--test-concurrency';

/**
 * The runner's arguments, in order. A --test-concurrency the caller passed goes ahead of
 * everything else: `npm test -- --test-concurrency=2` puts it after the files, where Node
 * reads it as one more file and runs at its default. With none, a local run on a machine
 * whose default is higher is capped at LOCAL_TEST_FILES.
 */
export function runnerArgs({ args, ci, cores }) {
  const own = [];
  const rest = [];
  for (let i = 0; i < args.length; i++) {
    if (args[i].startsWith(`${OPTION}=`)) own.push(args[i]);
    else if (args[i] === OPTION && i + 1 < args.length) own.push(`${OPTION}=${args[++i]}`);
    else rest.push(args[i]);
  }
  if (own.length === 0 && !ci && cores - 1 > LOCAL_TEST_FILES) own.push(`${OPTION}=${LOCAL_TEST_FILES}`);
  return [...own, ...rest];
}

/**
 * Puts this process below normal priority, which every process it starts afterwards inherits,
 * so other programs get the processor first. The run's total work is unchanged. Returns
 * whether the process is now at or under that priority.
 *
 * A run beside sustained normal-priority load gets little processor, and a test with a
 * deadline can then fail on correct code; `priority: 'normal'` (TEST_RUN_PRIORITY) leaves the
 * priority alone.
 */
export function yieldToOtherPrograms({ ci, priority }) {
  if (ci || priority === 'normal') return false;
  const target = os.constants.priority.PRIORITY_BELOW_NORMAL;
  try {
    // A larger number is a lower priority; one already lower is never raised.
    if (os.getPriority() < target) os.setPriority(target);
    return true;
  } catch {
    return false;
  }
}
