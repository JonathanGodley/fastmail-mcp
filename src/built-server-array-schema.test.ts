import { describe, it, before } from 'node:test';
import assert from 'node:assert/strict';
// The reusable JSON-RPC client, rather than a hand-rolled one: it matches responses
// by JSON-RPC id and settles every failure path, which a fresh client re-bugs.
import { createClient } from '../scripts/mcp-harness.mjs';
import { EMAIL_SORT_VALUES } from './jmap-email-filters.js';
import { FAKE_API_VALUE, testEnv, assertDistIsCurrent } from './testing/built-server-spawn-helpers.js';
import { arrayItems } from './testing/built-server-schema-helpers.js';

// ---------------------------------------------------------------------------
// 1b. The lenient array parameters advertise the string form they accept
// ---------------------------------------------------------------------------
//
// This server coerces a stringified array, but a client validates the ADVERTISED schema
// first, so a parameter declared `type: 'array'` has its string form rejected before any
// handler runs. Only the advertised schema says what a client will see, so this reads
// tools/list off the real process rather than the source.

// What a client can SEND is the fact under test, not how the schema spells it. A
// `type: ['array', 'string']` union and a two-branch `oneOf` admit the same values, so a
// rewrite of the union into `oneOf` must not fail this guard for a schema that behaves the
// same.
function admittedTypes(declared: any): string[] {
  const out = new Set<string>();
  const add = (t: any) => {
    for (const one of Array.isArray(t) ? t : (t ? [t] : [])) out.add(one);
  };
  add(declared.type);
  for (const branch of declared.oneOf ?? declared.anyOf ?? []) add(branch.type);
  return [...out].sort();
}

describe('edit_draft advertises the clearFields enum on its array elements', () => {
  before(() => assertDistIsCurrent());

  // The advertised inputSchema of one tool, from a server started with no FASTMAIL_* setting
  // beyond the token, so an ambient value cannot be what the assertion sees.
  async function toolSchema(name: string): Promise<any> {
    const env = testEnv();
    env.FASTMAIL_API_TOKEN = FAKE_API_VALUE;

    const client = createClient({ env });
    try {
      await client.init();
      const result: any = await client.list();
      return result.tools.find((t: any) => t.name === name).inputSchema;
    } finally {
      client.close();
    }
  }

  // The enum is what turns a bad field name into an error naming the nine valid ones. It
  // constrains the array elements and is the easiest thing to lose to a widening. Not covered
  // by the general drift guard below (#98), which pins the string-form sentence and the
  // coercer table but says nothing about an enum's contents.
  it('keeps the clearFields enum on the array elements', async () => {
    const schema = await toolSchema('edit_draft');
    assert.deepEqual(arrayItems(schema.properties.clearFields).enum, [
      'to', 'cc', 'bcc', 'replyTo', 'subject', 'textBody', 'htmlBody', 'attachments', 'forwardedMessageId',
    ]);
  });

  // #223. The schema spreads EMAIL_SORT_VALUES, which no source-text guard can read.
  for (const tool of ['search_emails', 'list_emails']) {
    it(`advertises the sortBy enum on ${tool} as the shared value set`, async () => {
      const schema = await toolSchema(tool);
      assert.deepEqual(schema.properties.sortBy?.enum, [...EMAIL_SORT_VALUES]);
    });
  }

  it('names isFlagged in the isPinned description of list_emails and search_emails', async () => {
    const silent: string[] = [];
    for (const tool of ['list_emails', 'search_emails']) {
      const schema = await toolSchema(tool);
      if (!schema.properties.isPinned.description.includes('isFlagged')) silent.push(tool);
    }
    assert.deepEqual(silent, [], `isPinned does not say which row field shows the mark on: ${silent.join(', ')}`);
  });
});

// ---------------------------------------------------------------------------
// 1b-ter. Array-side schema drift guard (#98)
// ---------------------------------------------------------------------------
//
// The array-side counterpart of the `lenient-boolean convention` in src/tool-schema-lenient-input.test.ts:
// a narrow `type: 'array'` makes a coercer unreachable through a validating client for the
// same reason a narrow `type: 'boolean'` does. Unlike the boolean guard, this reads tools/list
// off the built server rather than scanning source, because the ADVERTISED schema is what a
// client actually sees.
//
// Four things, each lost independently by a different mistake:
//
//   1. Every parameter admitting `array` also admits `string`.
//   2. No parameter carries `items` with no declared `type` at all: that shape
//      admits no `array`, so it slips past assertion 1 unseen.
//   3. Every array-admitting parameter keeps `items` and states which string forms it accepts,
//      in one of the sentences below, matched by SENTENCE TEXT rather than parameter name, so
//      `participants`' own wording is accepted on the same footing as the shared constants.
//   4. Every array-admitting parameter is named in the table below against the coercer that
//      reads it, checked in BOTH directions. Coercion is wired by hand per call site
//      (`assertKnownParams` in src/coerce.ts is key-strictness only), so a widened type with
//      no coercer is a silent fail-OPEN: a handler doing `for (const id of "abc")` iterates
//      characters. A name-pattern scan of the handlers cannot replace the table:
//      `coerceRecipients(a)` names none of to/cc/bcc/replyTo, and `fields` is read by
//      `parseEmailFields`.
//
// The walk covers top-level tool parameters and the properties of one that is itself an object
// (`recurrenceRule.byDay`). It does not reach an array's items, an object declared inside a
// `oneOf` or `anyOf` branch, or anything two levels down, and no test enforces that bound.

// The accepted string-form sentences, matched by substring. LENIENT_LIST_DESC and
// LENIENT_OBJECT_LIST_DESC (src/index-shared-descriptions.ts) are copied verbatim, which pins the
// exact prose a widening must not drop.
const ARRAY_STRING_FORM_SENTENCES = [
  'Accepts an array, or a single value, comma-separated string or JSON-encoded array as one string.',
  'Accepts an array, or a JSON-encoded array as one string; a comma-joined string is not accepted.',
  'The whole array may also be sent as a JSON string',
];

// Every array-admitting parameter the walk reaches, named against the coercer that reads its string
// form, derived by reading each call site in the index-*-calls.ts and handler modules.
const ARRAY_PARAM_COERCERS: Record<string, string> = {
  'list_emails.fields': 'email-list-handler.ts parseEmailFields() -> coerceStringArrayStrict',
  'get_email.fields': 'email-get-handler.ts parseEmailFields() -> coerceStringArrayStrict',
  'get_thread.fields': 'thread-handler.ts parseEmailFields() -> coerceStringArrayStrict',
  'search_emails.fields': 'email-list-handler.ts parseEmailFields() -> coerceStringArrayStrict',
  'search_emails.requiredMailboxes': 'email-list-handler.ts coerceStringArrayStrict',
  'search_emails.excludeMailboxes': 'email-list-handler.ts coerceStringArrayStrict',
  'draft_email.to': 'draft-email-handler.ts coerceRecipients() -> coerceStringArrayStrict',
  'draft_email.cc': 'draft-email-handler.ts coerceRecipients() -> coerceStringArrayStrict',
  'draft_email.bcc': 'draft-email-handler.ts coerceRecipients() -> coerceStringArrayStrict',
  'draft_email.replyTo': 'draft-email-handler.ts coerceRecipients() -> coerceStringArrayStrict',
  'draft_email.inReplyTo': 'draft-email-handler.ts coerceStringArrayStrict',
  'draft_email.references': 'draft-email-handler.ts coerceStringArrayStrict',
  'draft_email.attachments': 'draft-email-handler.ts coerceAttachments',
  'edit_draft.to': 'edit-draft-handler.ts coerceRecipients() -> coerceStringArrayStrict',
  'edit_draft.cc': 'edit-draft-handler.ts coerceRecipients() -> coerceStringArrayStrict',
  'edit_draft.bcc': 'edit-draft-handler.ts coerceRecipients() -> coerceStringArrayStrict',
  'edit_draft.replyTo': 'edit-draft-handler.ts coerceRecipients() -> coerceStringArrayStrict',
  'edit_draft.attachments': 'edit-draft-handler.ts coerceAttachments',
  'edit_draft.removeAttachments': 'edit-draft-handler.ts coerceStringArrayStrict',
  'edit_draft.clearFields': 'edit-draft-handler.ts coerceStringArrayStrict',
  'edit_draft.bodyEdits': 'edit-draft-handler.ts coerceBodyEdits',
  'create_contact.emails': 'contacts-handler.ts coerceContactEmails',
  'create_contact.phones': 'contacts-handler.ts coerceContactPhones',
  'create_contact.addresses': 'contacts-handler.ts coerceContactAddresses',
  'update_contact.emails': 'contacts-handler.ts coerceContactEmails',
  'update_contact.phones': 'contacts-handler.ts coerceContactPhones',
  'update_contact.addresses': 'contacts-handler.ts coerceContactAddresses',
  'update_contact.clearFields': 'contacts-handler.ts coerceStringArrayStrict',
  'create_calendar_event.participants': 'index-calendar-calls.ts coerceParticipants',
  'update_calendar_event.participants': 'index-calendar-calls.ts coerceParticipants',
  'create_calendar_event.reminders': 'caldav-event-create.ts createCalendarEvent() -> coerceReminders',
  'create_calendar_event.recurrenceRule.byDay': 'ical-recurrence-rule.ts coerceRecurrenceRule() -> coerceStringArrayStrict',
  'update_calendar_event.reminders': 'caldav-event-update.ts updateCalendarEvent() -> coerceReminders',
  'update_calendar_event.recurrenceRule.byDay': 'ical-recurrence-rule.ts coerceRecurrenceRule() -> coerceStringArrayStrict',
  'update_calendar_event.clearFields': 'index-calendar-calls.ts coerceStringArrayStrict',
  'create_task.recurrenceRule.byDay': 'ical-recurrence-rule.ts coerceRecurrenceRule() -> coerceStringArrayStrict',
  'update_task.recurrenceRule.byDay': 'ical-recurrence-rule.ts coerceRecurrenceRule() -> coerceStringArrayStrict',
  'update_task.clearFields': 'task-record.ts coerceStringArrayStrict',
  'archive_email.emailIds': 'index-email-change-calls.ts coerceStringArrayStrict',
  'add_labels.mailboxes': 'index-email-change-calls.ts coerceStringArrayStrict',
  'remove_labels.mailboxes': 'index-email-change-calls.ts coerceStringArrayStrict',
  'bulk_mark_read.emailIds': 'index-email-change-calls.ts coerceStringArrayStrict',
  'bulk_pin.emailIds': 'index-email-change-calls.ts coerceStringArrayStrict',
  'bulk_move.emailIds': 'index-email-change-calls.ts coerceStringArrayStrict',
  'bulk_delete.emailIds': 'index-email-change-calls.ts coerceStringArrayStrict',
  'bulk_add_labels.emailIds': 'index-email-change-calls.ts coerceStringArrayStrict',
  'bulk_add_labels.mailboxes': 'index-email-change-calls.ts coerceStringArrayStrict',
  'bulk_remove_labels.emailIds': 'index-email-change-calls.ts coerceStringArrayStrict',
  'bulk_remove_labels.mailboxes': 'index-email-change-calls.ts coerceStringArrayStrict',
};

describe('array-side schema drift guard (#98)', () => {
  let tools: any[];
  let bootError: unknown;

  // Spawned ONCE and shared by every test below, with the same env scrub as toolSchema(), so
  // an ambient setting cannot be what the assertions see.
  //
  // The spawn/init/list has its own try/catch: a throwing before() makes node:test report the
  // whole suite CANCELLED, not failed (fail 0, a green-looking exit). Storing the error and
  // asserting it in the first test turns a boot or tools/list failure into a failing
  // assertion instead.
  before(async () => {
    assertDistIsCurrent();
    const env = testEnv();
    env.FASTMAIL_API_TOKEN = FAKE_API_VALUE;

    try {
      const client = createClient({ env });
      try {
        await client.init();
        const result: any = await client.list();
        tools = result.tools;
      } finally {
        client.close();
      }
    } catch (err) {
      bootError = err;
      tools = [];
    }
  });

  function walkedParams(): { key: string; declared: any }[] {
    const out: { key: string; declared: any }[] = [];
    for (const tool of tools) {
      for (const [param, declared] of Object.entries<any>(tool.inputSchema.properties ?? {})) {
        out.push({ key: `${tool.name}.${param}`, declared });
        for (const [part, nested] of Object.entries<any>(declared.properties ?? {})) {
          out.push({ key: `${tool.name}.${param}.${part}`, declared: nested });
        }
      }
    }
    return out;
  }

  it('sees all 51 tools on the wire', () => {
    // Checked first, so a boot/list failure caught in before() reads as this test's failure
    // rather than every test below blaming an empty tool set on the wrong thing.
    assert.equal(
      bootError,
      undefined,
      `the built server failed to boot or answer tools/list, so every assertion in this ` +
        `describe block saw an empty tool set rather than a real check: ${bootError}`,
    );

    // A floor on the TOOL count, separate from the array-admitting floor below: a tool
    // removed outright shrinks `tools` itself, which every assertion below would absorb
    // silently. Pinned to the exact count so a single removal trips it. `>=` cannot see an
    // added tool, so raise this floor in the same change that adds one, or it loses
    // single-removal sensitivity.
    assert.ok(
      tools.length >= 51,
      `found only ${tools.length} tools (expected 51); either tools/list stopped returning the ` +
        'real surface, or a tool was removed with this floor not yet lowered to match',
    );
  });

  for (const name of ['respond_to_calendar_event', 'set_email_memo']) {
    it(`keeps ${name}'s description inside the 4,096 characters Claude Code loads upfront`, () => {
      const tool = tools.find((t: any) => t.name === name);
      assert.ok(tool, `${name} is not in tools/list`);
      assert.ok(tool.description.length < 4096, `the description runs to ${tool.description.length} characters`);
    });
  }

  // Read here, where each description is whole: the source holds shared constants by name.
  it('says nothing of an event, or of a start or end parameter, in any task tool', () => {
    const names = ['list_task_lists', 'create_task_list', 'list_tasks', 'create_task', 'update_task', 'complete_task', 'delete_task'];
    const textsIn = (value: any): string[] => (value === null || typeof value !== 'object' ? []
      : Object.entries(value).flatMap(([key, held]) => (key === 'description' && typeof held === 'string' ? [held] : textsIn(held))));
    for (const name of names) {
      const texts = textsIn(tools.find((t: any) => t.name === name));
      assert.ok(texts.length > 0, `${name} has no description on the wire`);
      for (const text of texts) assert.doesNotMatch(text, /\bevents?\b|\bseries\b|\bstart(s|ing)?\b|\bend(s|ing)?\b|\battendee|calendarId|eventId|list_calendar/i);
    }
  });

  it('says the download_attachment URL needs the API token as a Bearer header', () => {
    const { description } = tools.find((t: any) => t.name === 'download_attachment');
    assert.match(description, /returns a download URL, which must be fetched with the account's API token in an "Authorization: Bearer" header/);
    assert.ok(description.length <= 4096, `the description runs to ${description.length} characters`);
  });

  it('never advertises array without also admitting string', () => {
    const params = walkedParams();
    // A floor on the ARRAY-ADMITTING set, not the total walked: re-spelling every array
    // parameter as a narrow `type: 'string'` still walks every parameter, so a floor on the
    // walk would stay green through exactly the regression this guard catches. Pinned to the
    // exact count, like the tool floor above.
    const arrayAdmitting = params.filter((p) => admittedTypes(p.declared).includes('array'));
    assert.ok(
      arrayAdmitting.length >= 49,
      `found only ${arrayAdmitting.length} array-admitting parameters (expected 49); ` +
        'either admittedTypes() has stopped matching the live schema, or an array-admitting ' +
        'parameter was removed or narrowed with this floor not yet lowered to match',
    );

    const offenders = arrayAdmitting
      .filter((p) => !admittedTypes(p.declared).includes('string'))
      .map((p) => `${p.key} (declares ${JSON.stringify(p.declared.type ?? p.declared.oneOf ?? p.declared.anyOf)})`);
    assert.deepEqual(
      offenders,
      [],
      'these parameters admit array with no string alternative, so a validating client rejects ' +
        'the stringified form before any coercer runs. Cure, both halves: widen the type to ' +
        "admit 'string' too (LENIENT_LIST_DESC / LENIENT_OBJECT_LIST_DESC in src/index-shared-descriptions.ts are " +
        'the usual route, not a requirement — participants deliberately writes its own ' +
        'sentence) AND wire a coercer that actually reads the string form, or the widening ' +
        `ships with nothing behind it: ${offenders.join(', ')}`,
    );

    // No "admits string" filter needed: the assertion above has already thrown on any
    // array-admitting parameter that does not.
    const extraTypeOffenders = arrayAdmitting
      .filter((p) => admittedTypes(p.declared).some((t) => t !== 'array' && t !== 'string'))
      .map((p) => {
        const extra = admittedTypes(p.declared).filter((t) => t !== 'array' && t !== 'string');
        return `${p.key} (also admits ${extra.join(', ')})`;
      });
    assert.deepEqual(
      extraTypeOffenders,
      [],
      'these parameters admit array, string, AND a further type. The lenient-list convention ' +
        "is exactly the pair ['array', 'string'] — a client and a reader both learn the whole " +
        'admitted set from that pair alone, with no third type to account for. Whoever widened ' +
        'this needs to say why a third type belongs here, and either narrow back to the pair or ' +
        "document its own coercion path the same way the pair's two halves are documented: " +
        `${extraTypeOffenders.join(', ')}`,
    );
  });

  it('never advertises items with no declared type at all', () => {
    const offenders = walkedParams()
      .filter(({ declared }) => declared.items !== undefined && admittedTypes(declared).length === 0)
      .map((p) => p.key);
    assert.deepEqual(
      offenders,
      [],
      "these parameters carry 'items' with no 'type' at all — array-shaped to every reader and " +
        "to the schema's own intent, but admitting no 'array' means the previous assertion " +
        "skips them silently. Declare a type (['array', 'string'] if a coercer reads the " +
        `string form): ${offenders.join(', ')}`,
    );
  });

  it('keeps items and a documented string-form sentence on every array-admitting parameter', () => {
    const offenders: string[] = [];
    for (const { key, declared } of walkedParams()) {
      if (!admittedTypes(declared).includes('array')) continue;
      const missing: string[] = [];
      if (!arrayItems(declared)) missing.push('items');
      const description = String(declared.description ?? '');
      if (!ARRAY_STRING_FORM_SENTENCES.some((s) => description.includes(s))) missing.push('string-form sentence');
      if (missing.length > 0) offenders.push(`${key} (missing ${missing.join(' and ')})`);
    }
    assert.deepEqual(
      offenders,
      [],
      'a widening can drop items (degrading a named rejection into a generic one, per ' +
        "index-draft-tools.ts's clearFields comment) or the string-form sentence (leaving the type union " +
        'with no clue which strings actually work) without tripping the previous two ' +
        `assertions: ${offenders.join(', ')}`,
    );
  });

  it('names a coercer for every array-admitting parameter, matched to the wire in both directions', () => {
    const wireKeys = new Set(
      walkedParams()
        .filter((p) => admittedTypes(p.declared).includes('array'))
        .map((p) => p.key),
    );
    const tableKeys = new Set(Object.keys(ARRAY_PARAM_COERCERS));

    const untabled = [...wireKeys].filter((k) => !tableKeys.has(k)).sort();
    assert.deepEqual(
      untabled,
      [],
      'these array-admitting parameters are not named in ARRAY_PARAM_COERCERS, so nothing ' +
        'states which coercer is supposed to read their string form — add a row naming it ' +
        `(and confirm the coercer actually runs): ${untabled.join(', ')}`,
    );

    const stale = [...tableKeys].filter((k) => !wireKeys.has(k)).sort();
    assert.deepEqual(
      stale,
      [],
      'ARRAY_PARAM_COERCERS names a coercer for a parameter no longer on the wire (renamed, ' +
        `narrowed back to a plain array, or removed) — delete its row: ${stale.join(', ')}`,
    );
  });
});
