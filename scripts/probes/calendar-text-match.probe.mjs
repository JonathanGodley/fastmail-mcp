// Does Fastmail's CalDAV honour a calendar-query text-match on SUMMARY (#202), or ignore the
// filter and return everything? For each calendar in the home it counts the VEVENT resources
// with no filter, with an i;unicode-casemap text-match on a common letter, and with one on a
// nonsense string. Honoured means: the letter matches a strict subset and the nonsense string
// matches nothing. Read-only (PROPFIND and REPORT); output is counts, statuses and PASS/FAIL.
// Run: python scripts/probes/run-probe.py calendar-text-match.probe.mjs
import { makeChecker } from './probelib.mjs';

const USERNAME = process.env.FASTMAIL_CALDAV_USERNAME, PASSWORD = process.env.FASTMAIL_CALDAV_PASSWORD;
if (!USERNAME || !PASSWORD) { console.error('FASTMAIL_CALDAV_USERNAME / FASTMAIL_CALDAV_PASSWORD not set; run through run-probe.py'); process.exit(1); }
const { check, failures } = makeChecker();
const ROOT = 'https://caldav.fastmail.com/dav/';
const AUTH = 'Basic ' + Buffer.from(`${USERNAME}:${PASSWORD}`).toString('base64');
const dav = async (method, url, body, depth) => {
  if (!['PROPFIND', 'REPORT'].includes(method)) throw new Error('read-only probe');
  const r = await fetch(url, { method, headers: { Authorization: AUTH, 'Content-Type': 'text/xml', Depth: depth }, body });
  return { status: r.status, text: await r.text() };
};
const hrefIn = (t, n) => t.match(new RegExp(`<[\\w-]*:?${n}[^>]*>\\s*<[\\w-]*:?href>([^<]+)<`))?.[1];
const pf = p => `<d:propfind xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav"><d:prop><${p}/></d:prop></d:propfind>`;
const principal = new URL(hrefIn((await dav('PROPFIND', ROOT, pf('d:current-user-principal'), '0')).text, 'current-user-principal'), ROOT).href;
const home = new URL(hrefIn((await dav('PROPFIND', principal, pf('c:calendar-home-set'), '0')).text, 'calendar-home-set'), ROOT).href;
const listing = await dav('PROPFIND', home, pf('d:resourcetype'), '1');
const calendars = [...listing.text.matchAll(/<[\w-]*:?response>([\s\S]*?)<\/[\w-]*:?response>/g)].map(m => m[1])
  .filter(r => /<[\w-]*:?calendar\s*\/>/.test(r))
  .map(r => new URL(r.match(/<[\w-]*:?href>([^<]+)</)[1], ROOT).href);

const query = filter => `<c:calendar-query xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav"><d:prop><d:getetag/></d:prop><c:filter><c:comp-filter name="VCALENDAR"><c:comp-filter name="VEVENT">${filter}</c:comp-filter></c:comp-filter></c:filter></c:calendar-query>`;
const textMatch = s => `<c:prop-filter name="SUMMARY"><c:text-match collation="i;unicode-casemap">${s}</c:text-match></c:prop-filter>`;
const count = t => (t.match(/<[\w-]*:?getetag>/g) ?? []).length;

let all = 0, letter = 0, nonsense = 0;
const statuses = new Set();
for (const cal of calendars) {
  for (const [filter, add] of [['', n => { all += n; }], [textMatch('e'), n => { letter += n; }], [textMatch('zzqqxx-no-such-text'), n => { nonsense += n; }]]) {
    const r = await dav('REPORT', cal, query(filter), '1');
    statuses.add(r.status);
    add(count(r.text));
  }
}
console.log(`calendars ${calendars.length}; events ${all}; letter "e" ${letter}; nonsense ${nonsense}; statuses ${[...statuses].join(',')}`);
check('every REPORT answered 207', statuses.size === 1 && statuses.has(207));
check('a common letter matches a strict, non-empty subset', letter > 0 && letter < all);
check('a nonsense string matches nothing', nonsense === 0);
process.exit(failures() ? 1 : 0);
