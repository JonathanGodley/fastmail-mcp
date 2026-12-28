// The requests of a write to a repeating event that mails no one, whatever `notify` is (#146):
// `src/testing/series-requests.json` pins the ones sent now. Rewrite that file with `npx tsx scripts/series-requests-gen.mts`.

import { after, before, describe, it } from 'node:test';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import { getDefaultTimezone, setDefaultTimezone } from './email-formatter.js';
import { SYDNEY } from './testing/caldav-series-server.js';
import { CALLS, ORGANIZER, RECOVERIES, makeCall } from './testing/series-calls.js';

let zoneBefore: string | undefined;
before(() => { zoneBefore = getDefaultTimezone(); setDefaultTimezone(SYDNEY); });
after(() => setDefaultTimezone(zoneBefore));

const recorded = JSON.parse(readFileSync(new URL('./testing/series-requests.json', import.meta.url), 'utf8'));

describe('a series with no guests: every request is the one pinned', () => {
  for (const [name, call] of Object.entries({ ...CALLS, ...RECOVERIES })) {
    it(name, async () => {
      for (const notify of [undefined, true, false]) {
        const { requests, error } = await makeCall(call, { notify });
        assert.deepEqual(requests, recorded[name].alone, `notify: ${notify}`);
        assert.equal(error !== undefined, name in RECOVERIES, `${error}`);
      }
      if (name === 'create') return;
      for (const notify of [undefined, true, false]) {
        assert.deepEqual((await makeCall(call, { people: [ORGANIZER], notify })).requests, recorded[name].organizer, `with an organizer line, notify: ${notify}`);
      }
    });
  }
});
