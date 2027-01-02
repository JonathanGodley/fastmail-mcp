// Every zone the runtime knows, held for a century against its own offsets (#146). Apart from
// vtimezone-yearly-rule.test.ts because of its cost, which keeps it out of mutation runs.

import { it } from 'node:test';
import assert from 'node:assert/strict';
import { resolveCalendarInstantMs } from './coerce.js';
import { MAX_VTIMEZONE_SPAN_DAYS, generateVTimezone } from './vtimezone.js';
import { changesWritten, firstWrong } from './testing/vtimezone-text.js';

const DAY_MS = 24 * 60 * 60 * 1000;

// Each definition is written for one year and then held against the runtime for a century, as a
// century's scan takes a quarter of a second a zone. Where it does not last, the one written for
// the century must.
it('gives the runtime\'s own offsets from its first date to the end of a century, in every zone', t => {
  const counts = { fixed: 0, yearly: 0 };
  const lists: string[] = [];
  for (const zone of Intl.supportedValuesOf('timeZone')) {
    const start = resolveCalendarInstantMs('2027-01-11T09:00:00', zone);
    const end = start + MAX_VTIMEZONE_SPAN_DAYS * DAY_MS;
    let definition = generateVTimezone(zone, start, start + 366 * DAY_MS);
    assert.ok(changesWritten(definition, start)[0].ms <= start, `${zone} starts too late`);
    assert.equal(firstWrong(zone, definition, start + 366 * DAY_MS), undefined, `${zone}, one year`);
    if (!definition.includes('X-LIC-LOCATION:') || firstWrong(zone, definition, end) !== undefined) {
      definition = generateVTimezone(zone, start, end, '\r\n', true);
      assert.equal(firstWrong(zone, definition, end), undefined, `${zone}, a century`);
    }
    if (!definition.includes('X-LIC-LOCATION:')) lists.push(zone);
    else counts[definition.includes('RRULE') ? 'yearly' : 'fixed']++;
  }
  t.diagnostic(`fixed ${counts.fixed}, yearly ${counts.yearly}, listed ${lists.length}: ${lists.join(', ')}`);
  assert.ok(counts.fixed > 200 && counts.yearly > 80, JSON.stringify(counts));
});
