// Types for the pure helpers recheck-mutants.mjs exports to its unit test. Hand-written: keep in
// step with the script's exports.

type Location = { start: { line: number; column: number }; end: { line: number; column: number } };
type Mutant = { id: string; mutatorName: string; replacement: string; status: string; location: Location };
type Event = { failed: boolean; name: string; file?: string; stack: string };

export const USAGE: string;
export function parseArgs(argv: string[]): { report: string; ids?: string[]; tests: string[] } | { error: string };
export function selectMutants(report: { files?: Record<string, { source?: string; mutants?: Mutant[] }> }, ids?: string[]):
  ({ file: string; source: string; mutant: Mutant } | { id: string; file?: undefined; source?: undefined; mutant?: undefined })[];
export function anchorShifts(source: string, mutants: Pick<Mutant, 'location'>[], current: string): [reportLine: number, shift: number][];
export function shiftNear(anchors: [reportLine: number, shift: number][], line: number): number;
export function locate(source: string, location: Location, current: string, shift?: number | null):
  { at: number; length: number; line: number; lineChanged?: true; missing?: undefined; count?: undefined }
  | { missing: true; count?: undefined }
  | { count: number; missing?: undefined };
export function applyMutant(current: string, hit: { at: number; length: number }, mutant: Pick<Mutant, 'mutatorName' | 'replacement'>): string;
export function isTimeout(code: number | null, stderr: string): boolean;
export function testSite(stack: string, cwd?: string): string | null;
export function verdict(run: { timedOut: true } | { timedOut?: false; code: number | null; events: Event[]; stderr: string }, cwd?: string): string;
