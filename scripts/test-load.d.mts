// Types for test-load.mjs. Hand-written: keep in step with its exports.

/** Test files a local run has in progress at once. */
export declare const LOCAL_TEST_FILES: number;

/** The runner's arguments in order: a caller's --test-concurrency first, or the local cap, then the rest. */
export declare function runnerArgs(options: { args: string[]; ci: string | undefined; cores: number }): string[];

/** Puts this process, and what it starts afterwards, below normal priority. Returns whether it is now there. */
export declare function yieldToOtherPrograms(options: { ci?: string; priority?: string }): boolean;
