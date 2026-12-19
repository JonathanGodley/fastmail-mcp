#!/usr/bin/env node
// Re-checks mutants from a Stryker JSON report against the current tree, without re-running
// Stryker: after tests have been added or tightened, which survivors does a test now kill?
//
//   node scripts/recheck-mutants.mjs <report.json> [--ids <id>,<id>...] <test files...>
//
// Run it from the repo root; the report's file paths and the test files are relative to the
// current directory. Without --ids it takes every Survived mutant. The named test files are
// run once unmodified first, and it refuses to go on unless they pass. Then, for each mutant:
// the text it spans in the report's copy of the file is looked up in the current file, which
// may have moved lines since. One occurrence is used as it stands. Of several, the one with
// the same column and the same whole line(s) as in the report; where that text recurs, the
// one at the report's line moved as far as the file's nearest placed mutant moved, else
// unmoved. The span is replaced by the mutant's replacement, in parentheses as Stryker places
// an expression (a statement goes in bare), the test files run through scripts/run-tests.mjs,
// and the original bytes are written back and compared, also on SIGINT, SIGTERM and SIGHUP.
// Only SIGKILL or a crash can leave a mutant in place.
//
// One line per mutant: <id> <file>:<line> <mutator>: then
//   RED        a test failed; names the first and the file:line in a test file it failed at
//   GREEN      every test passed: the mutant still survives
//   ERROR      the run failed without a failing test, as when the mutant stops a file loading
//   TIMEOUT    run-tests.mjs passed its TEST_RUN_LIMIT_MS (inherited from the environment)
//   CHANGED    the span occurs once, on a line that differs from the report's, so it may be
//              other code; the run's verdict follows
//   MOVED      the span is no longer in the file
//   AMBIGUOUS  the span occurs more than once and nothing above picks one
// Exits 0 only if every mutant is RED; 1 otherwise; 2 on a usage error or a red baseline.
//
// This file is also the test reporter the run loads; it prints one marked JSON line per
// finished test and per line of a test file's stderr, which is all the parent reads.

import { spawn } from 'node:child_process';
import { readFileSync, writeFileSync } from 'node:fs';
import { constants } from 'node:os';
import { relative, resolve, sep } from 'node:path';
import { fileURLToPath, pathToFileURL } from 'node:url';
import { killTree } from './kill-tree.mjs';

const MARK = 'recheck-mutants-event ';
const SELF = fileURLToPath(import.meta.url);
const RUN_TESTS = resolve(SELF, '..', 'run-tests.mjs');
export const USAGE = 'usage: node scripts/recheck-mutants.mjs <report.json> [--ids <id>,<id>...] <test files...>';

export default async function* reporter(source) {
  for await (const { type, data } of source) {
    if (type === 'test:stderr') yield `${MARK}${JSON.stringify({ stderr: data.message })}\n`;
    if (type !== 'test:pass' && type !== 'test:fail') continue;
    if (data.details?.type === 'suite' || data.skip || data.todo) continue;
    let err = data.details?.error;
    if (err?.code === 'ERR_TEST_FAILURE' && err.cause) err = err.cause;
    yield `${MARK}${JSON.stringify({
      failed: type === 'test:fail',
      name: data.name,
      file: data.file,
      stack: err ? String(err.stack ?? err.message ?? err) : '',
    })}\n`;
  }
}

export function parseArgs(argv) {
  const [report, ...rest] = argv;
  let ids;
  if (rest[0] === '--ids') {
    if (!rest[1]) return { error: '--ids takes a comma-separated list of mutant ids' };
    ids = rest[1].split(',').filter(Boolean);
    rest.splice(0, 2);
  }
  if (!report || report.startsWith('-') || rest.length === 0 || rest.some((t) => t.startsWith('-'))) return { error: USAGE };
  return { report, ids, tests: rest };
}

/** The mutants to check: those named by id, in that order, else every Survived one. */
export function selectMutants(report, ids) {
  const all = Object.entries(report.files ?? {})
    .flatMap(([file, entry]) => (entry.mutants ?? []).map((mutant) => ({ file, source: entry.source ?? '', mutant })));
  if (!ids) return all.filter((m) => m.mutant.status === 'Survived');
  return ids.map((id) => all.find((m) => String(m.mutant.id) === id) ?? { id });
}

const eolOf = (text) => (text.includes('\r\n') ? '\r\n' : '\n');

/**
 * Where the text a mutant spans in `source`, the report's copy, now sits in `current`. Line
 * endings are compared as the current file's, whatever the report's were. `shift` is how far
 * nearby code has moved (`shiftNear`); null uses no line number at all.
 */
export function locate(source, location, current, shift = 0) {
  const lines = source.split(/\r?\n/);
  const { start, end } = location;
  const first = lines[start.line - 1];
  const last = lines[end.line - 1];
  if (first === undefined || last === undefined) return { missing: true };
  const eol = eolOf(current);
  const span = (start.line === end.line ? [first.slice(start.column - 1, end.column - 1)]
    : [first.slice(start.column - 1), ...lines.slice(start.line, end.line - 1), last.slice(0, end.column - 1)]).join(eol);
  if (span === '') return { missing: true };
  const hits = [];
  for (let i = current.indexOf(span); i !== -1; i = current.indexOf(span, i + 1)) hits.push(i);
  if (hits.length === 0) return { missing: true };
  const enclosing = lines.slice(start.line - 1, end.line).join(eol);
  const sameLine = (at) => {
    const lineStart = current.lastIndexOf('\n', at - 1) + 1;
    const after = current[lineStart + enclosing.length];
    return at - lineStart === start.column - 1 && current.startsWith(enclosing, lineStart)
      && (after === undefined || after === '\r' || after === '\n');
  };
  const lineOf = (at) => current.slice(0, at).split('\n').length;
  let chosen = hits.length === 1 ? hits : hits.filter(sameLine);
  // A line whose text recurs is told apart by where the report had it, moved as the file's
  // nearest placed mutant moved, or not moved at all.
  if (chosen.length > 1 && shift !== null) {
    for (const s of new Set([shift, 0])) {
      const atLine = chosen.filter((at) => lineOf(at) === start.line + s);
      if (atLine.length === 1) { chosen = atLine; break; }
    }
  }
  if (chosen.length !== 1) return { count: hits.length };
  const at = chosen[0];
  const line = lineOf(at);
  // A lone occurrence on a line that has changed may be other code that happens to match.
  return sameLine(at) ? { at, length: span.length, line } : { at, length: span.length, line, lineChanged: true };
}

/**
 * How far each of a file's mutants that sits on one unchanged line, found once, has moved:
 * [reportLine, shift] pairs in report-line order, for `shiftNear`.
 */
export function anchorShifts(source, mutants, current) {
  const anchors = new Map();
  for (const m of mutants) {
    const hit = locate(source, m.location, current, null);
    if (hit.at !== undefined && !hit.lineChanged) anchors.set(m.location.start.line, hit.line - m.location.start.line);
  }
  return [...anchors].sort((a, b) => a[0] - b[0]);
}

/** The shift of the anchor nearest `line`, the earlier on a tie, or 0 with none. */
export function shiftNear(anchors, line) {
  let best = null;
  for (const [at, shift] of anchors) {
    if (best === null || Math.abs(at - line) < Math.abs(best[0] - line)) best = [at, shift];
  }
  return best ? best[1] : 0;
}

// Stryker switches an expression mutant in with a conditional expression, so it behaves as if
// parenthesised, and a statement mutant with an if statement, where parentheses would turn
// `() => {}` into `() => ({})` or break the syntax. The statements it writes: an emptied block,
// an emptied switch case, `;` for a removed call statement, and a loop or if with its test
// replaced. A replacement `{}` from any other mutator is an object literal.
const isStatement = (mutant) => mutant.mutatorName === 'BlockStatement' || mutant.replacement.trim() === ';'
  || /^(?:case\b|default\s*:|for\s*\(|while\s*\(|do\b|if\s*\()/.test(mutant.replacement);

/** `current` with the located span replaced by the mutant, in the current file's line endings. */
export function applyMutant(current, hit, mutant) {
  const replacement = mutant.replacement.replace(/\r?\n/g, eolOf(current));
  const text = isStatement(mutant) ? replacement : `(${replacement})`;
  return current.slice(0, hit.at) + text + current.slice(hit.at + hit.length);
}

/** The first frame of a stack that is in a test file, as a cwd-relative path:line, or null. */
export function testSite(stack, cwd = process.cwd()) {
  for (const m of stack.matchAll(/(?:file:\/\/\/?)?((?:[A-Za-z]:)?[\\/][^\s():]*?):(\d+):\d+/g)) {
    const file = resolve(decodeURIComponent(m[1]).replace(/^\/([A-Za-z]:)/, '$1'));
    if (/\.test\.[cm]?[jt]s$/.test(file)) return `${relative(cwd, file).split(sep).join('/')}:${m[2]}`;
  }
  return null;
}

export function verdict(run, cwd = process.cwd()) {
  if (run.timedOut) return 'TIMEOUT - the run passed its TEST_RUN_LIMIT_MS';
  // A file that fails to load is reported as a failed test named by the file's path, which the
  // runner gives absolute or relative depending on the Node version, and possibly as a URL. Any
  // test's name passes through here, so a name that only looks like a URL must not throw.
  const pathOf = (p) => {
    try {
      return resolve(cwd, p.startsWith('file://') ? fileURLToPath(p) : p);
    } catch {
      return p;
    }
  };
  const loadFailure = run.events.find((e) => e.failed && e.file && pathOf(e.name) === pathOf(e.file));
  const first = run.events.find((e) => e.failed && e !== loadFailure);
  if (first) return `RED - "${first.name}" at ${testSite(first.stack) ?? 'no frame in a test file'}`;
  // The runner reports only "test failed" for a file that did not load; the cause is in the
  // file's stderr, after a code frame.
  const stderrLines = run.stderr.split('\n').map((l) => l.trim()).filter(Boolean);
  const cause = stderrLines.find((l) => /^[\w.]*(?:Error|Exception)\b.*:/.test(l)) ?? stderrLines[0] ?? 'no output';
  if (loadFailure) return `ERROR - ${relative(cwd, pathOf(loadFailure.name)).split(sep).join('/')} did not load: ${cause}`;
  if (run.code !== 0) return `ERROR - the run exited ${run.code} with no failing test: ${cause}`;
  return 'GREEN - every test passed';
}

/** Whether run-tests.mjs killed the run at its limit: it exits 1 with this message. */
export const isTimeout = (code, stderr) => code === 1 && /passed its \d+ ms limit/.test(stderr);

const current = { target: null, original: null, child: null };

function runTests(tests) {
  const args = [RUN_TESTS, `--test-reporter=${pathToFileURL(SELF).href}`, '--test-reporter-destination=stdout', ...tests];
  return new Promise((done, fail) => {
    // NODE_TEST_CONTEXT, inherited when this runs under a test, would make the run report to a
    // parent runner in its own protocol instead of through this reporter.
    const { NODE_TEST_CONTEXT, ...env } = process.env;
    const child = spawn(process.execPath, args, { stdio: ['ignore', 'pipe', 'pipe'], env });
    current.child = child;
    let stdout = '';
    let stderr = '';
    child.stdout.on('data', (b) => { stdout += b; });
    child.stderr.on('data', (b) => { stderr += b; });
    child.on('error', fail);
    child.on('close', (code) => {
      current.child = null;
      if (isTimeout(code, stderr)) return done({ timedOut: true });
      try {
        const marked = stdout.split('\n').filter((l) => l.startsWith(MARK)).map((l) => JSON.parse(l.slice(MARK.length)));
        const testStderr = marked.filter((e) => 'stderr' in e).map((e) => e.stderr).join('');
        done({ code, events: marked.filter((e) => !('stderr' in e)), stderr: `${testStderr}${stderr}` });
      } catch (e) {
        fail(new Error(`cannot read the test run's report: ${e.message}`));
      }
    });
  });
}

function restore() {
  if (current.target === null) return;
  writeFileSync(current.target, current.original);
  const back = readFileSync(current.target);
  if (!back.equals(current.original)) throw new Error(`${current.target} is not byte-identical after restore`);
  current.target = null;
}

function onSignal(signal) {
  // run-tests.mjs kills its own tree on a signal; on Windows a signal cannot reach it, so the
  // tree is killed from here.
  if (current.child) {
    const killError = process.platform === 'win32' ? killTree(current.child) : (current.child.kill('SIGTERM'), null);
    if (killError) console.error(`recheck-mutants: ${killError}`);
  }
  restore();
  console.error(`recheck-mutants: ${signal}; file restored`);
  process.exit(128 + constants.signals[signal]);
}

async function check({ id, file, source, mutant }, tests, report, anchorCache) {
  if (!mutant) return { line: `${id}: no such mutant in the report` };
  const target = resolve(file);
  let original;
  try {
    original = readFileSync(target);
  } catch (e) {
    return { line: `${mutant.id} ${file}:${mutant.location.start.line} ${mutant.mutatorName}: MOVED - cannot read the file: ${e.code ?? e.message}` };
  }
  const text = original.toString('utf8');
  if (!anchorCache.has(file)) anchorCache.set(file, anchorShifts(source, report.files[file].mutants ?? [], text));
  const hit = locate(source, mutant.location, text, shiftNear(anchorCache.get(file), mutant.location.start.line));
  const row = (line, v) => ({ line: `${mutant.id} ${file}:${line} ${mutant.mutatorName}: ${v}`, red: v.startsWith('RED') });
  if (hit.missing) return row(mutant.location.start.line, 'MOVED - the span is no longer in the file');
  if (hit.count) return row(mutant.location.start.line, `AMBIGUOUS - the span occurs ${hit.count} times`);
  let run;
  current.target = target;
  current.original = original;
  try {
    writeFileSync(target, applyMutant(text, hit, mutant));
    run = await runTests(tests);
  } finally {
    restore();
  }
  return row(hit.line, hit.lineChanged ? `CHANGED - its line differs from the report's; ${verdict(run)}` : verdict(run));
}

async function main(argv) {
  const args = parseArgs(argv);
  if (args.error) {
    console.error(args.error);
    return 2;
  }
  let report;
  try {
    report = JSON.parse(readFileSync(args.report, 'utf8'));
  } catch (e) {
    console.error(`recheck-mutants: cannot read ${args.report}: ${e.message}`);
    return 2;
  }
  const mutants = selectMutants(report, args.ids);
  if (mutants.length === 0) {
    console.log('No mutants to check.');
    return 0;
  }
  for (const signal of ['SIGINT', 'SIGTERM', 'SIGHUP']) process.on(signal, onSignal);
  const base = verdict(await runTests(args.tests));
  if (!base.startsWith('GREEN')) {
    console.error(`recheck-mutants: the tests do not pass unmodified: ${base}`);
    return 2;
  }
  let bad = false;
  const anchorCache = new Map();
  for (const m of mutants) {
    let result;
    try {
      result = await check(m, args.tests, report, anchorCache);
    } catch (e) {
      result = { line: `${m.mutant?.id ?? m.id}: ERROR - ${e.message}` };
    }
    if (!result.red) bad = true;
    console.log(result.line);
  }
  return bad ? 1 : 0;
}

if (process.argv[1] && resolve(process.argv[1]) === SELF) {
  process.exitCode = await main(process.argv.slice(2));
}
