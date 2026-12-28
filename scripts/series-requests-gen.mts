// Writes `src/testing/series-requests.json`, the requests each call in
// `src/testing/series-calls.ts` sends when it mails no one: `npx tsx scripts/series-requests-gen.mts`.
// The fixture pins those requests, so regenerate it only for a change meant to alter them.

import { writeFileSync } from 'node:fs';
import { setDefaultTimezone } from '../src/email-formatter.js';
import { CALLS, ORGANIZER, RECOVERIES, makeCall } from '../src/testing/series-calls.js';

setDefaultTimezone('Australia/Sydney');
const out: any = {};
for (const [name, call] of Object.entries({ ...CALLS, ...RECOVERIES })) {
  const a = await makeCall(call);
  out[name] = { alone: a.requests, ...(name === 'create' ? {} : { organizer: (await makeCall(call, { people: [ORGANIZER] })).requests }) };
}
writeFileSync(new URL('../src/testing/series-requests.json', import.meta.url), JSON.stringify(out, null, 1) + '\n');
