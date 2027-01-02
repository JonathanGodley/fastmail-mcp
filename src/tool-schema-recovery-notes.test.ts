// Recovery notes name only parameters the emitting tool has.
//
// The Trash/Spam exclusion note ends with a runnable recovery - "set includeTrash:true
// (or mailbox:"trash") to include them". Naming a parameter the tool does not declare is
// worse than saying nothing: the retry is rejected by the unknown-parameter guard, and the
// caller is left believing the withheld messages are unreachable.
//
// Nothing else enforces the pair. The note text is the same string on every tool that emits
// it, while the parameters are declared per tool, so both halves can look correct in
// isolation. The assertion is derived from both sides at once: which tools emit a note is
// read out of the handlers, and which parameters a note names is read out of the real
// emitter's output rather than a copy of its wording.

import { describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { buildExclusionNote } from './response-formatters.js';
import { collectToolParams, collectResolvedCaseBodies } from './testing/tool-schema-source-helpers.js';

// The tools whose handler appends buildExclusionNote to its response. Read from the source
// rather than listed here so a tool that starts emitting notes is covered the moment it
// does.
function collectNoteEmittingTools(): string[] {
  return [...collectResolvedCaseBodies()]
    .filter(([, body]) => body.some((line) => line.text.includes('buildExclusionNote(')))
    .map(([tool]) => tool);
}

// The parameter names the note actually prescribes, taken from the emitter's own output
// over every state it can report — a hidden count, the degraded count, an unresolved role,
// and the mixed case — rather than from a copy of its wording here. `includeTrash:true`,
// `includeSpam:true` and `mailbox:"trash"` all match; ordinary prose colons ("Note: 3 …")
// do not, because the lookahead requires a value straight after the colon.
function collectNoteParams(): string[] {
  const states: NonNullable<Parameters<typeof buildExclusionNote>[0]>[] = [
    { hidden: 3, excludedRoles: ['Trash', 'Spam'], unresolvedRoles: [] },
    { hidden: 2, excludedRoles: ['Trash'], unresolvedRoles: [] },
    { hidden: 1, excludedRoles: ['Spam'], unresolvedRoles: [] },
    { hidden: null, excludedRoles: ['Trash', 'Spam'], unresolvedRoles: [] },
    { hidden: 0, excludedRoles: [], unresolvedRoles: ['Trash', 'Spam'] },
    { hidden: 4, excludedRoles: ['Spam'], unresolvedRoles: ['Trash'] },
  ];
  const names = new Set<string>();
  for (const state of states) {
    for (const match of buildExclusionNote(state).matchAll(/\b([A-Za-z_][A-Za-z0-9_]*):(?=true|false|")/g)) {
      names.add(match[1]);
    }
  }
  return [...names];
}

describe('recovery notes name only parameters the tool has', () => {
  it('declares every parameter the Trash/Spam exclusion note prescribes', () => {
    const emitters = collectNoteEmittingTools();
    // Stops a scan that has silently stopped matching from passing against an empty set. With
    // exactly two emitters it also fires when one is lost; the includeTrash test names which.
    assert.ok(
      emitters.length >= 2,
      `found only ${emitters.length} tools appending buildExclusionNote; either the handler ` +
        `scan has stopped matching, or an emitter was lost (see the includeTrash test below)`,
    );
    const noteParams = collectNoteParams();
    assert.ok(
      noteParams.length >= 3,
      `extracted only ${noteParams.length} parameter names from the exclusion note; the note ` +
        `wording or the extraction has drifted`,
    );

    const params = collectToolParams();
    const missing: string[] = [];
    for (const tool of emitters) {
      const declared = params.get(tool);
      assert.ok(declared, `${tool} appends an exclusion note but is not in the tool arrays`);
      for (const name of noteParams) {
        if (!declared.has(name)) missing.push(`${tool}.${name}`);
      }
    }
    assert.deepEqual(
      missing,
      [],
      `this tool emits a note prescribing a parameter it does not declare, so following the ` +
        `note is rejected as an unknown parameter: ${missing.join(', ')}. Declare the ` +
        `parameter, or stop the tool emitting the note`,
    );
  });

  // A tool that declares includeTrash hides Trash by default, and the note is how it says so.
  // This is also what notices an emitter the scan has lost: emitters are found in a case body
  // and the handler-module functions it calls by name (see collectResolvedCaseBodies), so a
  // note appended in a module missing from HANDLER_FILES, or one call further down, drops out
  // of `emitters`, and the test above would then hold vacuously for it.
  it('appends the exclusion note in every tool that declares includeTrash', () => {
    const emitters = collectNoteEmittingTools();
    const declaring = [...collectToolParams()].filter(([, declared]) => declared.has('includeTrash')).map(([tool]) => tool);
    assert.ok(
      declaring.length >= 2,
      `found only ${declaring.length} tools declaring includeTrash; the schema scan has probably stopped matching`,
    );
    const silent = declaring.filter((tool) => !emitters.includes(tool));
    assert.deepEqual(
      silent,
      [],
      `these tools declare includeTrash but no buildExclusionNote call was found for them: ` +
        `${silent.join(', ')}. Either the tool hides Trash without saying so, or its note is ` +
        `appended where this scan cannot see it`,
    );
  });
});
