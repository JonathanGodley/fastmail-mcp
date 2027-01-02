// Types for the pure helpers mutation-test.mjs exports to its unit test. Hand-written: keep in
// step with the script's exports.

export const USAGE: string;
export const EXCLUDED_TESTS: string[];
export const MUTATE_ALL: string[];
export const TEST_HEAP_MB: number;
export function parseArgs(argv: string[]):
  | { all: true; shard?: { i: number; n: number }; concurrency?: number }
  | { commit: string; concurrency?: number }
  | { base: string; concurrency?: number }
  | { error: string };
export function workerCount(from: { concurrency?: number; ci: string | undefined; cores: number }):
  { concurrency?: number; source: string };
export function partition(files: [path: string, bytes: number][], n: number): string[][];
export function isMutable(file: string): boolean;
export function excludedBy(entry: string, file: string): boolean;
export function testFiles(srcNames: string[]): string[];
export function diffToRanges(diff: string): string[];
export function pruneIncremental<T extends object>(report: T, keep: string[]): Omit<T, 'files'> & { files: Record<string, any> };
export function reportOutputs(args: { all?: true; commit?: string; base?: string; shard?: { i: number; n: number } }):
  { reporters: string[]; tag: string };
