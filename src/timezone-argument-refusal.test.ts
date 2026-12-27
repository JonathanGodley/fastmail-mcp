import { it } from 'node:test';
import assert from 'node:assert/strict';
import { validateCallerTimezone } from './coerce.js';

it('a blank timeZone is refused with how to make an event whose times have no zone', () => {
  for (const blank of [null, '', ' ']) {
    assert.throws(() => validateCallerTimezone(blank), /A new event whose times have no zone at all is made with timeZone: "floating"\.$/);
  }
});
