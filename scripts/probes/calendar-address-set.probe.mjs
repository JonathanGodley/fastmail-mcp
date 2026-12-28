// calendar-address-set.probe.mjs - read-only CalDAV survey (#198).
//
// Settles two things about the configured account, which the "is this event this account's"
// check in update_calendar_event and respond_to_calendar_event rests on:
//   (a) whether any calendar collection carries its own calendar-user-address-set, and if so
//       whether it matches the principal's (so a per-calendar set would have to be read);
//   (b) the parameter NAMES (and SCHEDULE-AGENT values) on the ORGANIZER line and this
//       account's own ATTENDEE lines of every received invitation from 2025 to 2027, counted
//       by shape, with each invitation's STATUS.
//
// Read-only: PROPFIND and REPORT only. Prints counts and parameter names; never an address,
// a title or an id. Needs FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD.
// Run: node scripts/probes/calendar-address-set.probe.mjs
const U = process.env.FASTMAIL_CALDAV_USERNAME, P = process.env.FASTMAIL_CALDAV_PASSWORD;
if (!U || !P) { console.error('Set FASTMAIL_CALDAV_USERNAME and FASTMAIL_CALDAV_PASSWORD.'); process.exit(2); }
const ROOT = 'https://caldav.fastmail.com/dav/';
const AUTH = 'Basic ' + Buffer.from(`${U}:${P}`).toString('base64');
const dav = async (method, url, body, headers = {}) => {
  const r = await fetch(url, { method, headers: { Authorization: AUTH, 'Content-Type': 'text/xml;charset=UTF-8', ...headers }, body });
  return { status: r.status, text: await r.text() };
};
const el = (x, n) => x.match(new RegExp(`<(?:[\\w-]+:)?${n}(?:\\s[^>]*)?>([\\s\\S]*?)<\\/(?:[\\w-]+:)?${n}>`))?.[1];
const abs = h => new URL(h, ROOT).href;
const PF = p => `<?xml version="1.0"?><d:propfind xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav"><d:prop>${p}</d:prop></d:propfind>`;
const root = await dav('PROPFIND', ROOT, PF('<d:current-user-principal/>'), { Depth: '0' });
const principal = abs(el(el(root.text, 'current-user-principal'), 'href').trim());
const pp = await dav('PROPFIND', principal, PF('<c:calendar-home-set/><c:calendar-user-address-set/>'), { Depth: '0' });
const home = abs(el(el(pp.text, 'calendar-home-set'), 'href').trim());
const hrefs = s => [...(s ?? '').matchAll(/<(?:[\w-]+:)?href[^>]*>([^<]+)</g)].map(m => m[1].trim());
const principalSet = hrefs(el(pp.text, 'calendar-user-address-set'));
console.log('principal set: hrefs', principalSet.length, 'distinct', new Set(principalSet.map(h=>h.toLowerCase())).size, 'mailto', principalSet.filter(h => /^mailto:/i.test(h)).length);
const cols = await dav('PROPFIND', home, PF('<d:resourcetype/><c:calendar-user-address-set/>'), { Depth: '1' });
const responses = cols.text.split(/<(?:[\w-]+:)?response>/).slice(1);
let n = 0;
const calHrefs = [];
for (const r of responses) {
  if (!/calendar\s*\/>|<(?:[\w-]+:)?calendar\/>/.test(el(r, 'resourcetype') ?? '')) continue;
  n++;
  calHrefs.push(abs(el(r, 'href').trim()));
  const okProp = r.split(/<(?:[\w-]+:)?propstat>/).slice(1).find(ps => /200 OK/.test(ps) && /calendar-user-address-set/.test(ps));
  const set = okProp ? hrefs(el(okProp, 'calendar-user-address-set')) : null;
  const same = set ? set.length === principalSet.length && set.every((h, i) => h === principalSet[i]) : null;
  console.log(`collection ${n}: own set ${set ? `present, count ${set.length}, same as principal ${same}` : 'absent'}`);
}
// (b) scan events for an ORGANIZER not in the principal set
const mine = new Set(principalSet.filter(h => /^mailto:/i.test(h)).map(h => decodeURIComponent(h.slice(7)).toLowerCase()));
// Anything not shaped like a parameter name or a value the format defines could be the event's own text.
const token = s => (/^[A-Z0-9-]+$/i.test(s ?? '') ? s : '<other>');
const shapes = new Map();
let invites = 0;
for (const cal of calHrefs) {
  const rep = await dav('REPORT', cal, `<?xml version="1.0"?><c:calendar-query xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav"><d:prop><c:calendar-data/></d:prop><c:filter><c:comp-filter name="VCALENDAR"><c:comp-filter name="VEVENT"><c:time-range start="20250101T000000Z" end="20280101T000000Z"/></c:comp-filter></c:comp-filter></c:filter></c:calendar-query>`, { Depth: '1' });
  for (const data of rep.text.split(/<(?:[\w-]+:)?calendar-data[^>]*>/).slice(1)) {
    const ics = data.split(/<\/(?:[\w-]+:)?calendar-data>/)[0].replace(/&#13;/g, '\r').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"');
    const lines = ics.replace(/\r?\n[ \t]/g, '').split(/\r?\n/);
    const org = lines.find(l => /^ORGANIZER[;:]/i.test(l));
    if (!org) continue;
    const orgAddr = (org.match(/mailto:([^;:\s]+)\s*$/i)?.[1] ?? '').toLowerCase();
    if (mine.has(orgAddr)) continue;
    invites++;
    const params = l => l.replace(/"[^"]*"/g, '').split(':')[0].split(';').slice(1).map(p => { const [k, v] = p.split('='); return /^SCHEDULE-AGENT$/i.test(k) ? `${k}=${token(v)}` : token(k).toUpperCase(); }).sort().join(',');
    const own = lines.filter(l => /^ATTENDEE[;:]/i.test(l) && mine.has((l.match(/mailto:([^;:\s]+)\s*$/i)?.[1] ?? '').toLowerCase()));
    const distinct = new Set(own.map(l => (l.match(/mailto:([^;:\s]+)\s*$/i)?.[1] ?? "").toLowerCase())).size;
    const key = `DISTINCT${distinct} ORG[${params(org)}] OWN-ATT x${own.length}[${own.map(params).join(' | ')}] STATUS:${token(lines.find(l => /^STATUS:/i.test(l))?.slice(7) ?? '-')}`;
    shapes.set(key, (shapes.get(key) ?? 0) + 1);
  }
}
console.log('received invitations seen:', invites);
for (const [k, v] of shapes) console.log(v, k);
