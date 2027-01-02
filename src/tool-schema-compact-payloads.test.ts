// Compact result payloads (#40).
//
// Every JSON result item goes out through one of two seams in coerce.ts - toolJson, or
// redactedJson where the values may carry credentials. Neither takes an indent argument, and
// TypeScript rejects a second argument to either. What nothing else catches is a new handler
// reaching past them for a bare JSON.stringify with an indent: the cost is invisible at the
// call site and only shows up in the response. The number of sites is deliberately not
// written down here - it moves whenever a handler is refactored, and the scan below pins it.
//
// So the scan finds JSON.stringify CALL SITES — every shipped .ts under src/, recursively,
// with comments and string/template/regex literals blanked first so only real syntax is left
// — and asserts two things about each: that it passes no third argument (an indent, whatever
// the replacer looks like), and that it is one of the listed non-payload uses.
//
// What that second half buys is NOT redaction ("the seam is what redacts" is false):
// toolJson is a bare JSON.stringify with no replacer, and it is nearly every seam call site.
// It buys serialisation in ONE place: neither seam accepts an indent, so "no payload can be
// pretty-printed" becomes a property of two function signatures rather than of a text scan
// that has to keep finding every call site forever.
//
// Where redaction does run: redactedJson is the only serialiser that redacts, and it has one
// call site (the archive_email result in index-email-change-calls.ts). Success payloads on every
// other path are not redacted. Every error reply is redacted centrally in index.ts's CallTool
// catch, so a registered credential in a server error description is caught there, not here.
//
// It is not a small cost. Indentation is bytes the reader pays for that nothing parses, and
// it scales with the number of JSON tokens rather than with the content, so it varies with a
// payload's shape rather than its size — measured live against one real account when the
// change landed (2026-08): 17.3% of a 25-message list page, 24.9% of that same page under
// raw:true, 28.5% of a mailbox listing (many small flat objects, the most delimiters per byte
// of content) and 6.5% of a single get_email (one long body string, which has no delimiters
// to indent). A point-in-time measurement, not a rate: the full table is on issue #106.

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { SRC_DIR } from './testing/tool-schema-source-helpers.js';
import { collectSourceFiles, type StringifyCall, findStringifyCalls, findStringifyAliases } from './testing/tool-schema-stringify-helpers.js';

// The JSON.stringify calls that are NOT payload serialisation, keyed by file with an exact
// count, so ADDING one to an already-listed file still has to be justified here. The count
// catches an addition and not a substitution: swapping contact-card.ts's prose-quoting call
// for a payload serialisation leaves the count at 1 and passes. Everything else has to go
// through toolJson / redactedJson (see the header for what that does and does not buy).
const NON_PAYLOAD_STRINGIFY: Record<string, { count: number; why: string }> = {
  'caldav-comparison.ts': { count: 2, why: 'the last-resort sort key for calendar rows, and comparisonState, the form calendar records and their parts are compared in; neither is emitted' },
  'coerce.ts': { count: 2, why: 'the seams themselves - toolJson and redactedJson' },
  'contact-card.ts': { count: 1, why: 'echoEntry, which quotes a dropped/added entry into a prose sentence' },
  'jmap-session.ts': { count: 1, why: 'the HTTP request body POSTed to the JMAP endpoint' },
  'response-formatters.ts': { count: 1, why: 'builds a Map key from a value tuple, never emitted' },
  'snooze.ts': { count: 1, why: 'the HTTP request body POSTed to the JMAP endpoint on the web session' },
  'task-record.ts': { count: 1, why: 'contentOf, the form two versions of a task are compared in, never emitted' },
};

describe('result payloads are serialised compact', () => {
  const sourceFiles = collectSourceFiles();

  it('no JSON.stringify passes an indent argument', () => {
    const offenders: string[] = [];
    for (const file of sourceFiles) {
      const source = readFileSync(join(SRC_DIR, file), 'utf8');
      for (const call of findStringifyCalls(source)) {
        // Three arguments means an indent was passed, whatever the replacer looks like:
        // `null`, `undefined`, a named function or an inline arrow all reach the same
        // pretty-printed output, and only the third argument decides.
        if (call.args >= 3) offenders.push(`src/${file}:${call.line} (${call.snippet})`);
      }
    }
    assert.deepEqual(
      offenders,
      [],
      `a result payload is pretty-printed. Indentation is bytes the caller pays for that ` +
        `nothing parses (6.5-28.5% of a real payload depending on its shape, measured live ` +
        `on one account in 2026-08 - see the header comment). Serialise through ` +
        `toolJson - or redactedJson where a value could carry a credential - both in ` +
        `coerce.ts: ${offenders.join(', ')}`,
    );
  });

  it('every JSON.stringify outside the seam is a listed non-payload use', () => {
    const counts = new Map<string, StringifyCall[]>();
    for (const file of sourceFiles) {
      const calls = findStringifyCalls(readFileSync(join(SRC_DIR, file), 'utf8'));
      if (calls.length > 0) counts.set(file, calls);
    }
    const problems: string[] = [];
    // Aliasing first: `const j = JSON.stringify` then `j(v, null, 2)` passes both the
    // argument walk and the per-file count, because neither ever sees the invocation.
    for (const file of sourceFiles) {
      const aliases = findStringifyAliases(readFileSync(join(SRC_DIR, file), 'utf8'));
      if (aliases.length > 0) {
        problems.push(
          `src/${file} references JSON.stringify without calling it (${aliases.map((l) => `:${l}`).join(', ')}); ` +
            `an alias is invoked somewhere this scan cannot see it`,
        );
      }
    }
    for (const [file, calls] of counts) {
      const allowed = NON_PAYLOAD_STRINGIFY[file];
      if (!allowed) {
        problems.push(
          `src/${file} has ${calls.length} bare JSON.stringify call(s) ` +
            `(${calls.map((c) => `:${c.line}`).join(', ')})`,
        );
      } else if (calls.length !== allowed.count) {
        problems.push(
          `src/${file} has ${calls.length} bare JSON.stringify call(s), expected ${allowed.count} ` +
            `(${allowed.why}); the extra one is at ${calls.map((c) => `:${c.line}`).join(', ')}`,
        );
      }
    }
    // An entry that matches nothing means the scan has stopped seeing a site it used to see,
    // which is the failure mode a text scan rots into. Caught here so a broken scanner cannot
    // pass by finding nothing.
    for (const file of Object.keys(NON_PAYLOAD_STRINGIFY)) {
      if (!counts.has(file)) problems.push(`src/${file} is listed as a non-payload use but no JSON.stringify was found in it`);
    }
    assert.deepEqual(
      problems,
      [],
      `What is checked: every JSON.stringify call written literally in a shipped src/ file ` +
        `(recursively, excluding *.test.ts and src/testing/), spelled with either a plain dot ` +
        `or an optional one, must either serialise something that is not a tool result ` +
        `payload - and be listed in NON_PAYLOAD_STRINGIFY with the reason and an exact ` +
        `per-file count - or go through toolJson / redactedJson in coerce.ts. Referencing ` +
        `JSON.stringify without calling it is reported too, since an alias would be invoked ` +
        `out of sight. What is NOT checked, and this list is meant to be exhaustive: that ` +
        `the value handed to a seam is the whole payload; a per-file count catching a ` +
        `SUBSTITUTION rather than an addition; serialisation reached indirectly through some ` +
        `other helper that itself calls a seam; a destructured \`const { stringify } = JSON\` ` +
        `or a computed \`JSON['stringify']\`; arguments supplied by a spread ` +
        `(\`JSON.stringify(...[v, null, 2])\` walks as ONE argument, so the indent is invisible ` +
        `to the count); and anything in dist/. ` +
        `Findings: ${problems.join('; ')}`,
    );
  });
});
