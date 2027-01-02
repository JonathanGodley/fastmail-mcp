// Shared by jmap-client-set-errors.test.ts and jmap-client-resolve-mailbox.test.ts. Test-only, and in
// src/testing/ for the reasons given in mock-calls.ts.

import { registerSecret } from '../coerce.js';

// A registered synthetic secret, long enough that placed after 40 characters it crosses the
// 64-code-point echo bound.
export const REGISTERED = 'zzQX-jmap-synthetic-value';
registerSecret(REGISTERED);
