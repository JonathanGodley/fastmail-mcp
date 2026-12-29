// Types for test-load.mjs. Hand-written: keep in step with its exports.

/** Test files a local run has in progress at once. */
export declare const LOCAL_TEST_FILES: number;

/** The runner arguments that cap a local run's test files; none in CI or when the caller set one. */
export declare function concurrencyArgs(options: { args: string[]; ci: string | undefined; cores: number }): string[];

/** Puts this process, and what it starts afterwards, below normal priority. Returns whether it was done. */
export declare function yieldToOtherPrograms(options: { ci: string | undefined }): boolean;
