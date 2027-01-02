// The approval prompt for update_calendar_event plans the write from its own copy of the
// handler's argument mapping (updateEventFields in approval-preview.ts). If the two differ, a
// person approves a different write from the one that runs. The copy is observed through a fake
// calendar; the handler in index-calendar-calls.ts makes its own client, so it is read as text, as
// is the tool's inputSchema in index-calendar-tools.ts, which decides the parameters checked. Not seen: a handler that reassigns
// `args.title` before reading it, and a preview that drops an empty value (`title || undefined`)
// or makes one field depend on another.

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { readdirSync, readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { approvalPreview } from './approval-preview.js';
import type { PreviewSources } from './approval-preview.js';
import * as coerce from './coerce.js';

const TOOL = 'update_calendar_event';
const SRC_DIR = dirname(fileURLToPath(import.meta.url));
const INDEX_LINES = readdirSync(SRC_DIR).filter(f => /^index(-[\w-]+)?\.ts$/.test(f))
  .flatMap(f => readFileSync(join(SRC_DIR, f), 'utf8').split(/\r?\n/));

/** The parameters the tool's inputSchema declares, without eventId, which names the event and is not a field. */
function schemaFields(): string[] {
  const start = INDEX_LINES.findIndex(l => l.trim() === `name: '${TOOL}',`);
  assert.ok(start >= 0, `found no ${TOOL} entry in the tool lists in src/index*.ts`);
  const open = INDEX_LINES.findIndex((l, i) => i > start && l.trim() === 'properties: {');
  const indentOf = (line: string) => line.search(/\S/);
  const close = INDEX_LINES.findIndex((l, i) => i > open && l.trim() !== '' && indentOf(l) <= indentOf(INDEX_LINES[open]));
  assert.ok(INDEX_LINES[close]?.trim().startsWith('}'), `the ${TOOL} inputSchema has a property indented too little: ${INDEX_LINES[close]?.trim()}`);
  const names: string[] = [];
  let isInside = false;
  for (const line of INDEX_LINES.slice(open + 1, close)) {
    const text = line.trim();
    if (text === '' || text.startsWith('//')) continue;
    const depth = indentOf(line) - indentOf(INDEX_LINES[open]);
    if (isInside && depth > 2) continue;
    if (isInside && depth === 2 && /^[})]/.test(text)) {
      isInside = false;
      continue;
    }
    const name = depth === 2 ? /^(\w+): /.exec(text)?.[1] : undefined;
    assert.ok(name, `expected a property of the ${TOOL} inputSchema, two spaces inside \`properties\`, at: ${text}`);
    names.push(name);
    isInside = /[{(]$/.test(text);
  }
  const fields = names.filter(name => name !== 'eventId');
  assert.ok(fields.length > 0, `read no properties from the ${TOOL} inputSchema`);
  return fields;
}

/** Each field the handler passes to updateCalendarEvent, with the function it is read through, or null for one passed on as it came. */
function handlerFields(): Map<string, string | null> {
  const start = INDEX_LINES.findIndex(l => l.trim().startsWith(`case '${TOOL}':`));
  assert.ok(start >= 0, `found no ${TOOL} case in src/index*.ts`);
  const end = INDEX_LINES.findIndex((l, i) => i > start && /^\s*case '/.test(l));
  const code = INDEX_LINES.slice(start, end).filter(l => !l.trimStart().startsWith('//')).join('\n')
    .replace(/\/\*[\s\S]*?\*\//g, '');
  const names = (list: string | undefined) => (list ?? '').split(',').map(n => n.trim()).filter(Boolean);
  const calls = code.split('updateCalendarEvent(').length - 1;
  assert.equal(calls, 1, `the ${TOOL} case must call updateCalendarEvent( once, for its \`fields\` to be all it writes`);
  // Adjacent, so nothing can change `fields` between the two.
  const passed = names(/const fields = \{([^}]*)\};\s*const result = await davClient\.updateCalendarEvent\(eventId, fields\);/.exec(code)?.[1]);
  assert.ok(passed.length > 0, `cannot read the fields the ${TOOL} case writes; this test needs ` +
    '`const fields = { ... };`, untyped and with no comment inside, then at once `const result = await davClient.updateCalendarEvent(eventId, fields);`');
  const asPassed = names(/const \{([^}]*)\} = args as any;/.exec(code)?.[1]);
  const coerced = new Map([...code.matchAll(/const (\w+) = (\w+)\(\(args as any\)\.\1(?:, '\1')?\);/g)].map(m => [m[1], m[2]]));
  return new Map(passed.map(name => {
    const reader = asPassed.includes(name) ? null : coerced.get(name);
    assert.notEqual(reader, undefined, `cannot tell how the ${TOOL} case reads \`${name}\`; this test needs it named alone in ` +
      `\`fields\`, and read by a bare name in \`const { ... } = args as any;\` or by \`const ${name} = reader((args as any).${name});\`, with '${name}' as the only other argument`);
    return [name, reader!];
  }));
}

/** The fields the preview plans a call from, or undefined when it refused the call before planning. */
async function previewFields(args: Record<string, unknown>): Promise<Record<string, unknown> | undefined> {
  let planned: Record<string, unknown> | undefined;
  const calendar: Partial<ReturnType<PreviewSources['calendar']>> = {
    findCalendarObjectByUID: async () => ({ matches: [], addressed: false, unreadable: [], brokenCollections: [] }),
    getCalendarEventById: async () => ({
      event: { id: 'e1', url: 'u', title: 'Lunch', start: '2026-01-15T12:00', end: '2026-01-15T13:00' },
      scheduling: { role: 'none', mailed: [], silent: [], ended: false },
    }),
    planCalendarUpdate: async (_id, fields) => {
      planned = { ...fields };
      return { notify: false, role: 'none', ended: false, endKnown: false, guests: [], unreadableGuests: 0 };
    },
  };
  const unused = () => { throw new Error('not used'); };
  await approvalPreview(
    { tool: TOOL, input: JSON.stringify({ eventId: 'e1', ...args }) },
    { mail: unused, contacts: unused, tasks: unused, calendar: () => calendar as ReturnType<PreviewSources['calendar']> },
  );
  return planned;
}

// For each coerced parameter, a value its coercion visibly changes, then one it refuses, which
// a more lenient reader would let through.
const COERCED: Record<string, { changed: unknown; refused: unknown }> = {
  participants: { changed: ['sam@example.com', 'alex@example.com'], refused: [{ email: 'sam@example.com', unknownKey: 'x' }] },
  clearFields: { changed: 'description,location', refused: [5] },
};

/**
 * A value of its own for every declared parameter, spaced so that trimming one shows. The preview
 * itself also reads `series` as a boolean; another parameter it reads so needs a value here too.
 */
const probeArgs = () => Object.fromEntries(schemaFields().map(name =>
  [name, COERCED[name]?.changed ?? (name === 'series' ? ' TRUE ' : ` probe ${name} `)]));

async function plannedFromEveryParameter(): Promise<Record<string, unknown>> {
  const planned = await previewFields(probeArgs());
  assert.ok(planned, 'the preview never called planCalendarUpdate, so nothing below was compared');
  return planned;
}

describe('update_calendar_event\'s approval prompt plans from the fields its handler writes', () => {
  it('passes the same field names', async () => {
    assert.deepEqual(Object.keys(await plannedFromEveryParameter()).sort(), [...handlerFields().keys()].sort(),
      'the preview (actual) and the handler (expected) pass different fields: bring updateEventFields and the handler into step');
  });

  it('passes every parameter the inputSchema declares, and no other', async () => {
    const mapped = new Set([...Object.keys(await plannedFromEveryParameter()), ...handlerFields().keys()]);
    assert.deepEqual([...mapped].sort(), schemaFields().sort(),
      'the fields passed (actual) are not the parameters declared (expected)');
  });

  it('passes an uncoerced parameter on as it came', async () => {
    const args = probeArgs();
    const planned = await plannedFromEveryParameter();
    const plain = [...handlerFields()].filter(([, reader]) => reader === null).map(([name]) => name);
    const pick = (from: Record<string, unknown>) => Object.fromEntries(plain.map(name => [name, from[name]]));
    assert.deepEqual(pick(planned), pick(args), 'the preview changes a value the handler passes on as it came');
  });

  it('leaves every parameter the call omits undefined', async () => {
    const planned = await previewFields({});
    assert.ok(planned, 'the preview never called planCalendarUpdate for a call that names only the event');
    assert.deepEqual(Object.entries(planned).filter(([, value]) => value !== undefined), [],
      'the preview gives a parameter the call omits a value');
  });

  it('reads a coerced parameter as the handler does', async () => {
    const readers = new Map([...handlerFields()].filter(([, reader]) => reader !== null));
    assert.deepEqual([...readers.keys()].sort(), Object.keys(COERCED).sort(),
      'the handler coerces other parameters (actual) than COERCED holds values for (expected)');
    for (const [name, reader] of readers) {
      const read = (coerce as Record<string, unknown>)[reader!];
      assert.ok(typeof read === 'function', `${reader}, which the handler reads ${name} through, is not in coerce.ts`);
      const { changed, refused } = COERCED[name];
      const outcome = (value: unknown): unknown => {
        try { return read(value, name); } catch { return 'refused'; }
      };
      for (const value of [changed, refused]) {
        const planned = await previewFields({ [name]: value });
        assert.deepEqual(planned ? planned[name] : 'refused', outcome(value),
          `the preview (actual) reads ${name} ${JSON.stringify(value)} otherwise than the handler's ${reader} (expected)`);
      }
      assert.notDeepEqual(outcome(changed), changed, `${reader} no longer changes COERCED.${name}.changed: choose another value`);
      assert.equal(outcome(refused), 'refused', `${reader} no longer refuses COERCED.${name}.refused: choose another value`);
    }
  });
});
