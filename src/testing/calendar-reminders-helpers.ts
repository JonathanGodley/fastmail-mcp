// Shared by the calendar-reminders-*.test.ts files. Test-only, and in src/testing/ for the
// reasons given in mock-calls.ts.

import assert from 'node:assert/strict';
import { coerceReminders } from '../calendar-reminders.js';
import type { ReminderOffset, ReminderSpec } from '../calendar-reminders.js';
import { InvalidInputError } from '../coerce.js';

export const LOGIN = 'owner@example.com';
export const MIN = 60, HOUR = 3600, DAY = 86400;
export const s = (seconds: number): ReminderOffset => ({ days: 0, seconds });

// The class is asserted with the message: a plain Error maps to InternalError, not InvalidParams.
export function refused(fn: () => unknown, message: RegExp): void {
  assert.throws(fn, (e: unknown) => {
    assert.ok(e instanceof InvalidInputError, `expected InvalidInputError, got ${String(e)}`);
    assert.match(e.message, message);
    return true;
  });
}
export const wanted = (list: unknown) => coerceReminders(list) ?? [];
export const one = (entry: unknown): ReminderSpec => wanted([entry])[0];
