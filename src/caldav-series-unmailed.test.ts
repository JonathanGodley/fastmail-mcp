// A write to a repeating event that mails no one is sent exactly as it was before series with
// guests were taken (#146): `src/testing/series-requests.json` holds the requests recorded then.
// Rewrite that file with `npx tsx scripts/series-requests-gen.mts`.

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

describe('a series with no guests: every request is the one sent before guests were taken', () => {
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
