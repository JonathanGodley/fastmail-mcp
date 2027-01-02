import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { SNOOZE_TOOLS } from './snooze.js';
import { SRC_DIR, INDEX_FILES, HANDLER_FILES, readLines, readToolGroups, readToolLines, collectToolParams, collectCaseBodies } from './testing/tool-schema-source-helpers.js';

// Every handler function has the same type, so the compiler accepts any pairing in TOOL_GROUPS; a
// tool paired with a function that has no case for it is listed, and answers "Unknown tool".
describe('every listed tool is answered by the function its group names', () => {
  const caseNames = (lines: string[]) => lines.flatMap((l) => /^\s*case '([^']+)':/.exec(l)?.[1] ?? []);

  it('has a case for each tool in the function paired with its array, and no case for any other tool', () => {
    const toolsByModule = new Map<string, string[]>();
    const missing: string[] = [];
    for (const { call, lines } of readToolGroups()) {
      const importLine = new RegExp(`^import \\{ ${call} \\} from '\\./([\\w-]+)\\.js';$`);
      const module = readLines('index.ts').flatMap((l) => importLine.exec(l)?.[1] ?? [])[0];
      assert.ok(module, `could not find the import of ${call} in src/index.ts`);
      const file = `${module}.ts`;
      const source = readLines(file);
      const start = source.findIndex((l) => l.startsWith(`export async function ${call}(`));
      assert.notEqual(start, -1, `could not find ${call} in src/${file}`);
      const cases = caseNames(source.slice(start, source.indexOf('}', start)));
      const tools = lines.flatMap((l) => /^ {8}name: '([a-z][a-z0-9_]*)',$/.exec(l)?.[1] ?? []);
      missing.push(...tools.filter((tool) => !cases.includes(tool)).map((tool) => `${tool} (${call})`));
      toolsByModule.set(file, [...(toolsByModule.get(file) ?? []), ...tools]);
    }
    assert.deepEqual(missing, [], 'these tools are listed, but the function their group names has no case for them');

    const callsModules = INDEX_FILES.filter((f) => /-calls\.ts$/.test(f));
    assert.deepEqual(
      callsModules.sort(),
      [...toolsByModule.keys()].sort(),
      'the index-*-calls.ts modules scanned are not the modules TOOL_GROUPS takes its functions from',
    );
    const extra = callsModules.flatMap((file) => caseNames(readLines(file))
      .filter((tool) => !toolsByModule.get(file)!.includes(tool)).map((tool) => `${tool} (src/${file})`));
    assert.deepEqual(extra, [], 'these cases are for tools that no group paired with their module lists');
  });

  it('has a case in index.ts for each snooze tool, and for no other', () => {
    assert.deepEqual(caseNames(readLines('index.ts')).sort(), SNOOZE_TOOLS.map((t) => t.name).sort());
  });

  // The checks in the tool-schema-*.test.ts files read the tools through TOOL_GROUPS, so one added past it goes unchecked.
  it('joins the groups into TOOLS and adds nothing to them', () => {
    assert.deepEqual(
      readLines('index.ts').filter((l) => l.startsWith('const TOOLS =')),
      ['const TOOLS = TOOL_GROUPS.flatMap(group => group.tools);'],
    );
  });
});

// The `required` array each tool declares, keyed by tool name. Every tool writes its
// required list on one line (`required: ['emailId', 'mailboxes'],`), so no brace-tracking
// is needed.
function collectRequiredParams(): Map<string, Set<string>> {
  const required = new Map<string, Set<string>>();
  let current: string | undefined;
  for (const line of readToolLines()) {
    const name = /^ {8}name: '([a-z][a-z0-9_]*)',$/.exec(line);
    if (name) {
      current = name[1];
      continue;
    }
    if (!current) continue;
    const req = /^\s*required: \[(.*)\],$/.exec(line);
    if (req) {
      const names = [...req[1].matchAll(/'([^']*)'/g)].map((m) => m[1]);
      required.set(current, new Set(names));
    }
  }
  return required;
}

// A caller may address the event by its resource url; the confirmation reports the event's
// UID, which updateCalendarEvent returns, not the caller's own argument. The record's author
// wrote that UID, so it is quoted through describeUntrustedAt.
describe('update_calendar_event echoes the resolved event id', () => {
  // The sentence lives in updateCalendarEventContent, whose echo of result.eventId is pinned in
  // caldav-reminders-update.test.ts; this pins that the case hands it the client's result.
  it('reports its result through updateCalendarEventContent', () => {
    const body = collectCaseBodies().get('update_calendar_event');
    assert.ok(body, 'could not find the update_calendar_event case in src/index*.ts');
    const code = body.join('\n');
    assert.match(code, /const result = await davClient\.updateCalendarEvent\(eventId, fields\);/);
    assert.match(code, /content: updateCalendarEventContent\(result, buildBrokenCollectionNote\(result\.brokenCollections, 'write'\)\)/);
  });

  // One read and then left out of `fields` would be accepted and silently ignored.
  it('passes on every parameter it reads', () => {
    const code = collectCaseBodies().get('update_calendar_event')!.join('\n');
    const names = (match: RegExpMatchArray | null) => (match?.[1] ?? '').split(',').map(n => n.trim()).filter(Boolean);
    const read = names(code.match(/const \{ ([^}]*) \} = args as any;/)).filter(n => n !== 'eventId');
    assert.ok(read.length > 10, `read only ${read.length} parameters out of the case`);
    const passed = names(code.match(/const fields = \{ ([^}]*) \};/));
    assert.deepEqual([...read, 'participants', 'clearFields'].sort(), passed.sort());
  });

  // A record in a thrown error would never reach the caller, whose client shows the message alone.
  it('and a whole-series write that failed is returned with its record, not thrown', () => {
    const source = readFileSync(join(SRC_DIR, 'index.ts'), 'utf8').replace(/\r\n/g, '\n');
    const branch = source.indexOf('if (error instanceof SeriesWriteError) {\n      return seriesWriteErrorResult(redactSecrets(error.message), error);\n    }');
    const generic = source.indexOf('Tool execution failed: ');
    assert.ok(branch > source.indexOf('  } catch (error) {\n    // EVERY branch below') && branch < generic, 'the shared catch returns it before the generic error');
  });

  // The sentences live in deleteCalendarEventContent, whose echo of deleted.eventId and the url
  // is pinned in caldav-client-delete-occurrence-told.test.ts; this pins that the case hands it the client's result.
  it('and delete_calendar_event reports its result through deleteCalendarEventContent', () => {
    const body = collectCaseBodies().get('delete_calendar_event');
    assert.ok(body, 'could not find the delete_calendar_event case in src/index*.ts');
    const code = body.join('\n');
    assert.match(code, /const deleted = await davClient\.deleteCalendarEvent\(eventId, occurrence, notify, \{ series, fromOccurrence \}\);/);
    assert.match(
      code,
      /return \{ content: deleteCalendarEventContent\(deleted, buildBrokenCollectionNote\(deleted\.brokenCollections, 'write'\)\) \};/,
    );
  });
});

// A falsy guard would refuse `eventId: 0` or `false` as "required" before the client's
// type refusal could name the real problem; only an absent id is "required".
describe('the calendar event handlers require eventId by presence, not truthiness', () => {
  for (const tool of ['get_calendar_event', 'update_calendar_event', 'delete_calendar_event', 'respond_to_calendar_event']) {
    it(tool, () => {
      const body = collectCaseBodies().get(tool);
      assert.ok(body, `could not find the ${tool} case in src/index*.ts`);
      const code = body.join('\n');
      assert.match(code, /if \(eventId == null\) \{/, `${tool} must guard eventId with == null`);
    });
  }
});

// Each scope/status flag has to be read from the argument of the SAME name. The handlers
// read them positionally into an options object
// (`includeTrash: coerceBool((args as any).includeTrash)`), where swapping two names is a
// one-character edit that type-checks, runs, and silently inverts which folder is hidden.
//
// This covers the wiring only. The DEFAULT each list_emails/search_emails flag falls back
// to, and the append of the exclusion note, are pinned in email-list-handler.test.ts.
describe('scope flags are wired to their own argument', () => {
  it('reads every coerceBool flag from the argument of the same name', () => {
    // `const raw = coerceBool((args as any).raw, 'raw')`, `raw: coerceBool(args?.raw, 'raw')`
    // and the `a.` receiver the compose handlers use. The second argument is the name a
    // refusal reports, so it is held to the same rule. A coerceBool over a bare identifier (an
    // already-destructured or renamed local) has no argument name to compare against and
    // is deliberately not matched.
    const pattern =
      /(?:const\s+([A-Za-z_][A-Za-z0-9_]*)\s*=|([A-Za-z_][A-Za-z0-9_]*)\s*:)\s*coerceBool\(\s*(?:\(args as any\)|args\?|args|a)\.([A-Za-z_][A-Za-z0-9_]*)\s*,\s*'([A-Za-z_][A-Za-z0-9_]*)'\s*\)/;
    const pairs: string[] = [];
    const mismatches: string[] = [];
    for (const file of HANDLER_FILES) {
      readLines(file).forEach((line, i) => {
        if (line.trimStart().startsWith('//')) return;
        const match = pattern.exec(line);
        if (!match) return;
        const target = match[1] ?? match[2];
        const argument = match[3];
        const reported = match[4];
        pairs.push(`${target}<-${argument}`);
        if (target !== argument) mismatches.push(`src/${file}:${i + 1} assigns ${target} from ${argument}`);
        if (reported !== argument) mismatches.push(`src/${file}:${i + 1} reads ${argument} but names ${reported} in its refusal`);
      });
    }
    assert.ok(
      pairs.length >= 20,
      `matched only ${pairs.length} coerceBool argument reads; the scan has probably stopped matching`,
    );
    assert.deepEqual(
      mismatches,
      [],
      `a boolean is read from an argument of a different name, which silently applies the ` +
        `caller's answer to the wrong parameter: ${mismatches.join(', ')}`,
    );
  });
});

// The label tools' array parameter is `mailboxes`, not `mailboxIds` (#91), pinned on all
// four label tools in both the SCHEMA and the HANDLER half. A handler-only revert would
// advertise `mailboxes` while reading `mailboxIds`, rejecting every correct call as if the
// required array were missing.
describe('label tools take mailboxes, not mailboxIds (#91)', () => {
  it('declares mailboxes (required) and never mailboxIds on every label tool', () => {
    const params = collectToolParams();
    const labelTools = ['add_labels', 'remove_labels', 'bulk_add_labels', 'bulk_remove_labels'];
    const required = collectRequiredParams();
    for (const tool of labelTools) {
      const declared = params.get(tool);
      assert.ok(declared, `${tool} is missing from the tool arrays - the schema scan has drifted`);
      assert.ok(declared.has('mailboxes'), `${tool} no longer declares 'mailboxes' - has the parameter been renamed again?`);
      assert.ok(!declared.has('mailboxIds'), `${tool} still declares the old 'mailboxIds' name alongside (or instead of) 'mailboxes' - #91 renamed it, with no alias`);
      const requiredSet = required.get(tool);
      assert.ok(requiredSet, `${tool} has no 'required' array in its schema`);
      assert.ok(requiredSet.has('mailboxes'), `${tool}'s 'required' list does not name 'mailboxes' - it should still be required, just under the new name`);
      assert.ok(!requiredSet.has('mailboxIds'), `${tool}'s 'required' list still names the old 'mailboxIds' key`);
    }
  });

  it('reads (args as any).mailboxes, never .mailboxIds, in every label tool handler', () => {
    const bodies = collectCaseBodies();
    const labelTools = ['add_labels', 'remove_labels', 'bulk_add_labels', 'bulk_remove_labels'];
    for (const tool of labelTools) {
      const body = bodies.get(tool);
      assert.ok(body, `${tool} has no case body in src/index*.ts - the handler scan has drifted`);
      assert.ok(
        body.some((l) => l.includes('(args as any).mailboxes')),
        `${tool}'s handler never reads (args as any).mailboxes - the schema may advertise ` +
          `'mailboxes' while the handler still reads a different key, which would reject every ` +
          `correct call as if the required array were missing`,
      );
      assert.ok(
        !body.some((l) => l.includes('(args as any).mailboxIds')),
        `${tool}'s handler still reads (args as any).mailboxIds - #91 renamed the parameter to ` +
          `'mailboxes' with no alias, so this key is never sent by a caller`,
      );
    }
  });
});

// get_recent_emails was deleted (#92); list_emails with a small `limit` covers it. Pinned so
// a revert, or a copy-pasted tool that reintroduces the name, fails here.
describe('get_recent_emails is gone (#92)', () => {
  it('is absent from the TOOLS literal', () => {
    const params = collectToolParams();
    assert.ok(
      !params.has('get_recent_emails'),
      'get_recent_emails is still declared in the tool arrays - #92 deleted this tool with ' +
        'no replacement; list_emails with a small limit covers the same need',
    );
  });
});

// The handler half of the transparency wiring (#194). built-server-calendar-schema.test.ts proves the
// parameter is ADVERTISED; this proves each tool's case reads it and hands it on. A
// schema with no handler silently ignores a value the caller sent, and the caldav-client
// tests, which call the client directly, cannot see that.
describe('the calendar write handlers read transparency and pass it on (#194)', () => {
  const CALENDAR_WRITE_TOOLS = ['create_calendar_event', 'update_calendar_event'];

  it('destructures transparency out of args in both handlers', () => {
    const bodies = collectCaseBodies();
    for (const tool of CALENDAR_WRITE_TOOLS) {
      const body = bodies.get(tool);
      assert.ok(body, `${tool} has no case body in src/index*.ts - the handler scan has drifted`);
      const destructure = body.find((l) => l.includes('} = args as any;'));
      assert.ok(destructure, `${tool}'s handler no longer destructures args - the handler scan has drifted`);
      assert.ok(
        /\btransparency\b/.test(destructure),
        `${tool}'s handler never reads transparency out of args, so a caller that sets busy/free ` +
          'has it dropped between the schema and the CalDAV client with no error',
      );
    }
  });

  it('forwards transparency into the object it hands the CalDAV client', () => {
    const bodies = collectCaseBodies();
    for (const tool of CALENDAR_WRITE_TOOLS) {
      // Destructuring alone would satisfy the test above while the value went nowhere. A
      // forwarding site is a line where the name sits as an object-literal member — excluding
      // the destructure itself and the McpError lines, where `transparency` appears in the
      // required-a-field guard and in that error's own prose.
      const forwarding = bodies.get(tool)!.filter((l) =>
        !l.includes('args as any') && !l.includes('McpError') && /\btransparency\s*[,}]/.test(l));
      assert.ok(
        forwarding.length > 0,
        `${tool}'s handler destructures transparency but never passes it on: the value reaches ` +
          'the case and stops there',
      );
    }
  });
});

// The six bulk email tools' success text has to route through one of the two shared
// formatters (#185): formatBulkEmailResult for five of them, or formatLabelRemoval (which
// keeps its own and is NOT folded into the new one) for bulk_remove_labels. Otherwise a
// duplicated id collapses to one write while the reported count still claims every
// submitted id changed.
//
// Pinned by ENUMERATING every `case 'bulk_…':` handler, not by banning the inline
// `emailIds.length` string: a seventh bulk tool that aliased the length to a local, or
// inlined `new Set(emailIds).size` and skipped the formatter, would ship the #185 defect
// while reading green against a ban on one string.
describe('bulk email tools return their success text via a shared formatter (#185)', () => {
  it('every case whose name starts with bulk_ calls formatBulkEmailResult or formatLabelRemoval', () => {
    const bodies = collectCaseBodies();
    const bulkTools = [...bodies.keys()].filter((name) => name.startsWith('bulk_'));
    // A floor, not an exact count: test_bulk_operations is excluded because its name does
    // not start with bulk_ - it counts server-derived distinct ids from its own results,
    // not caller-supplied emailIds, so #185 does not apply to it. Raise this number when a
    // seventh bulk_* tool is added; a scan that has stopped matching at all would otherwise
    // pass the assertion below vacuously.
    assert.ok(
      bulkTools.length >= 6,
      `found only ${bulkTools.length} bulk_* cases; the case-body scan has probably stopped matching`,
    );
    // EVERY `text:` line in the case body, not just the first: a case with two return paths
    // (an early one through the formatter, a later inline one on some other branch) must not
    // read as conforming just because the first line found happens to route correctly.
    const offenders: string[] = [];
    for (const tool of bulkTools) {
      const body = bodies.get(tool)!;
      const textLines = body.filter((l) => l.startsWith('text:'));
      if (textLines.length === 0) {
        offenders.push(`${tool} (no text: line found in its case body)`);
        continue;
      }
      const nonConforming = textLines.filter((l) =>
        !(/text:\s*formatBulkEmailResult\(/.test(l) || /text:\s*formatLabelRemoval\(/.test(l))
      );
      if (nonConforming.length > 0) {
        offenders.push(`${tool} (${nonConforming.join(' | ')})`);
      }
    }
    assert.deepEqual(
      offenders,
      [],
      'these bulk_* tools do not return their success text via formatBulkEmailResult or ' +
        `formatLabelRemoval, so a change to either could reintroduce #185 with nothing here ` +
        `to catch it: ${offenders.join('; ')}`,
    );
  });
});

describe('check_function_availability lists every tool', () => {
  it('names each tool the server declares in one of its functions lists', () => {
    const declared = [...collectToolParams().keys()];
    assert.ok(declared.length >= 40, `expected the tool arrays to yield every tool, got ${declared.length}`);
    const body = collectCaseBodies().get('check_function_availability');
    assert.ok(body, 'could not find the check_function_availability case in src/index*.ts');
    const listed = new Set<string>();
    for (const m of body.join('\n').matchAll(/functions:\s*\[([^\]]*)\]/g)) {
      for (const n of m[1].matchAll(/'([a-z_]+)'/g)) listed.add(n[1]);
    }
    assert.deepEqual(declared.filter((t) => !listed.has(t)), []);
  });
});
