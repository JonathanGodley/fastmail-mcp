// What this probe settles
// -----------------------
// What Fastmail's OWN clients write on the wire when a user authors a calendar event —
// the raw stored iCalendar, fetched back untouched. docs/fastmail-action-availability.md
// is extended by measurement, never by inference from a role's name, and #165 lists the
// shapes still unmeasured (UNTIL and BYDAY recurrence forms, a DST-spanning all-day
// event, a whole-series edit). The workflow: the operator authors events in a Fastmail
// client with distinctive titles, then this dumps each matching resource's calendar-data
// exactly as stored, so the client-authored byte-shape can be recorded.
//
// Usage (via the token launcher, which injects the CalDAV app password):
//
//   python scripts/probes/run-probe.py client-authored-events.probe.mjs [title-substring ...]
//
// Any event whose SUMMARY contains one of the given substrings is dumped; with no
// arguments it matches the reference-event set authored 22 Aug 2026 ("A timed event
// where you ..."). The query window is relative — 30 days back to 120 days ahead — so
// freshly authored events are always in range.
//
// Raw CalDAV over bare fetch (PROPFIND discovery → calendar-query REPORT), not the built
// server and not tsdav: the point is what the client wrote, with none of our parsing in
// the way. Read-only; creates and deletes nothing. It unwraps the CDATA the server wraps
// calendar-data in.
//
// WHAT IS PRINTED AS STORED is an allow-list; every property and parameter still shows its name:
//  - the values of SHOWN_VALUES (dates, rules, sequence, status, alarm triggers and the like), of
//    any X- property that is TRUE or FALSE, and every line inside a VTIMEZONE;
//  - SUMMARY, LOCATION and DESCRIPTION, only in an event whose own SUMMARY contains one of the
//    substrings given: that is the invented test data the probe is run for, so never pass a
//    substring that real events contain;
//  - on ORGANIZER and ATTENDEE, the PARTSTAT, ROLE, RSVP, CUTYPE and SCHEDULE-* parameters. The
//    address prints as <this account> or <guest N>, numbered by first appearance in the run;
//  - on other properties, the parameters in SHOWN_PARAMETERS.
// Everything else prints as <masked>. The account name and email-shaped strings are redacted even
// in what is shown. A line with anything masked prints unfolded; the rest are the bytes stored.
// Calendars print as a count and a number, never a name, and no URL or href is printed.

const USERNAME = process.env.FASTMAIL_CALDAV_USERNAME;
const PASSWORD = process.env.FASTMAIL_CALDAV_PASSWORD;
if (!USERNAME || !PASSWORD) {
  console.error('FASTMAIL_CALDAV_USERNAME / FASTMAIL_CALDAV_PASSWORD not set.');
  process.exit(1);
}
const AUTH = 'Basic ' + Buffer.from(`${USERNAME}:${PASSWORD}`).toString('base64');
const ROOT = 'https://caldav.fastmail.com/dav/';

// An uncaught error's own properties can hold the URL it was about, so only its kind is printed.
process.on('uncaughtException', err => {
  console.error(`FAIL  stopped by ${err?.name ?? 'an error'}${err?.code ? ` (${err.code})` : ''}`);
  process.exit(1);
});

// An address can be percent-encoded.
const redact = s => String(s)
  .split(USERNAME).join('<account>')
  .split(encodeURIComponent(USERNAME)).join('<account>')
  .replace(/[A-Z0-9._%+-]+(?:@|%40)[A-Z0-9.-]+\.[A-Z]{2,}/gi, '<email>');

// --- printing a record: the allow-list of the header

const SHOWN_VALUES = new Set(['BEGIN', 'END', 'VERSION', 'PRODID', 'CALSCALE', 'METHOD', 'DTSTART', 'DTEND', 'DURATION', 'RRULE', 'EXDATE', 'RDATE',
  'RECURRENCE-ID', 'SEQUENCE', 'STATUS', 'TRANSP', 'DTSTAMP', 'CREATED', 'LAST-MODIFIED', 'TRIGGER', 'ACTION', 'REPEAT', 'CLASS', 'PRIORITY',
  'SHOW-WITHOUT-TIME', 'X-JMAP-USEDEFAULTALERTS', 'X-JMAP-DEFAULT-ALARM']);
const SHOWN_PARAMETERS = new Set(['TZID', 'VALUE', 'RELATED', 'RELTYPE', 'RANGE', 'LANGUAGE']);
const EVENT_TEXT = new Set(['SUMMARY', 'LOCATION', 'DESCRIPTION']);

const PROPERTY_LINE = /^([\w-]+)((?:;[\w-]+=(?:"[^"]*"|[^";:])*)*):(.*)$/;
const unescapeText = value => value.replace(/\\([\\;,nN])/g, (_, c) => (/n/i.test(c) ? '\n' : c));

// Who a line names, as a label that is the same all through the run.
const bareAddress = value => {
  const bare = value.trim().replace(/^"|"$/g, '').replace(/^mailto:/i, '').toLowerCase();
  try { return decodeURIComponent(bare); } catch { return bare; }
};
const ownAddresses = new Set([bareAddress(USERNAME)]);
const guestLabels = new Map();
const labelOf = value => {
  const address = bareAddress(value);
  if (ownAddresses.has(address)) return '<this account>';
  if (!guestLabels.has(address)) guestLabels.set(address, `<guest ${guestLabels.size + 1}>`);
  return guestLabels.get(address);
};

/** The lines of a record, each as stored and taken apart, with the event it is in and whether it is
 *  in a time zone definition. */
function recordLines(data) {
  const open = [];
  let event;
  return data.replace(/\r\n/g, '\n').trim().split(/\n(?![ \t])/).map(stored => {
    const line = stored.replace(/\n[ \t]/g, '');
    const [, name = '', params = '', value = ''] = PROPERTY_LINE.exec(line) ?? [];
    const key = name.toUpperCase();
    if (key === 'BEGIN') {
      open.push(value.toUpperCase());
      if (value.toUpperCase() === 'VEVENT') event = { titles: [] };
    }
    if (key === 'SUMMARY' && open.at(-1) === 'VEVENT') event.titles.push(unescapeText(value));
    const entry = { stored, line, name, key, params, value, event: open.includes('VEVENT') ? event : undefined, inZone: open[1] === 'VTIMEZONE' };
    if (key === 'END') open.pop();
    return entry;
  });
}
const isWanted = (event, wanted) => event !== undefined && event.titles.some(title => wanted.some(w => title.includes(w)));
const holdsWanted = (data, wanted) => recordLines(data).some(({ event }) => isWanted(event, wanted));

function shownLine({ line, name, key, params, value, event, inZone }, wanted) {
  if (!name) return line && '<a line this probe cannot take apart, not printed>';
  if (inZone) return redact(line);
  const person = key === 'ORGANIZER' || key === 'ATTENDEE';
  const shownParams = params.replace(/;([\w-]+)=((?:"[^"]*"|[^";:])*)/g, (whole, param) => {
    const shown = person ? /^(PARTSTAT|ROLE|RSVP|CUTYPE|SCHEDULE-[\w-]+)$/i.test(param) : SHOWN_PARAMETERS.has(param.toUpperCase());
    return shown ? redact(whole) : `;${param}=<masked>`;
  });
  if (person) return `${name}${shownParams}:${/^mailto:/i.exec(value)?.[0] ?? ''}${labelOf(value)}`;
  const shown = SHOWN_VALUES.has(key) || (key.startsWith('X-') && /^(TRUE|FALSE)$/i.test(value)) || (EVENT_TEXT.has(key) && isWanted(event, wanted));
  return `${name}${shownParams}:${shown ? redact(value) : '<masked>'}`;
}

/** A record fit to print. A line stays folded as stored unless something in it was masked. */
const printable = (data, wanted) => recordLines(data).map((entry) => {
  const shown = shownLine(entry, wanted);
  return shown === entry.line ? entry.stored : shown;
}).join('\n');
// --- end of printing a record

async function dav(method, url, { body, headers = {} } = {}) {
  const res = await fetch(url, {
    method,
    headers: {
      Authorization: AUTH,
      ...(body !== undefined ? { 'Content-Type': 'text/xml;charset=UTF-8' } : {}),
      ...headers,
    },
    body,
  });
  return { status: res.status, text: await res.text() };
}

const el = (xml, name) => {
  const m = xml.match(new RegExp(`<(?:[\\w-]+:)?${name}(?:\\s[^>]*)?>([\\s\\S]*?)<\\/(?:[\\w-]+:)?${name}>`));
  return m ? m[1] : undefined;
};
const elAll = (xml, name) =>
  [...xml.matchAll(new RegExp(`<(?:[\\w-]+:)?${name}(?:\\s[^>]*)?>([\\s\\S]*?)<\\/(?:[\\w-]+:)?${name}>`, 'g'))].map(m => m[1]);
const responses = xml => elAll(xml, 'response');
const abs = href => new URL(href, ROOT).href;
const unescapeXml = s => s
  .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"')
  .replace(/&#(\d+);/g, (_, n) => String.fromCharCode(+n)).replace(/&amp;/g, '&');

// XML text that may carry CDATA sections (Cyrus wraps calendar-data and display names in them).
// The unwrap is POSITIONAL: section contents are literal and spliced back where they sat, and
// only the text around them is unescaped. Returning only the sections would drop mixed text;
// unescaping everything would corrupt a literal `&amp;` inside a section.
const decodeXmlText = s => {
  let out = '';
  let i = 0;
  for (;;) {
    const start = s.indexOf('<![CDATA[', i);
    if (start < 0) return out + unescapeXml(s.slice(i));
    const end = s.indexOf(']]>', start + 9);
    // Unterminated section: nothing reliable left to splice, so treat the rest as ordinary text
    // rather than dropping it.
    if (end < 0) return out + unescapeXml(s.slice(i));
    out += unescapeXml(s.slice(i, start)) + s.slice(start + 9, end);
    i = end + 3;
  }
};

const PROPFIND = props =>
  `<?xml version="1.0" encoding="utf-8"?>\n<d:propfind xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav">` +
  `<d:prop>${props.map(p => `<${p}/>`).join('')}</d:prop></d:propfind>`;

const davInstant = iso => `${new Date(iso).toISOString().slice(0, 19).replace(/[-:.]/g, '')}Z`;
const queryXml = (s, e) =>
  `<?xml version="1.0" encoding="utf-8"?>\n` +
  `<c:calendar-query xmlns:c="urn:ietf:params:xml:ns:caldav" xmlns:d="DAV:">` +
  `<d:prop><d:getetag/><c:calendar-data/></d:prop>` +
  `<c:filter><c:comp-filter name="VCALENDAR"><c:comp-filter name="VEVENT">` +
  `<c:time-range start="${davInstant(s)}" end="${davInstant(e)}"/>` +
  `</c:comp-filter></c:comp-filter></c:filter></c:calendar-query>`;

const WANTED = process.argv.slice(2).length ? process.argv.slice(2) : ['A timed event where you'];
if (WANTED.some(w => !w.trim())) {
  console.error('FAIL  a blank title substring would match every event.');
  process.exit(1);
}

const DAY = 24 * 60 * 60 * 1000;
const windowStart = new Date(Date.now() - 30 * DAY).toISOString();
const windowEnd = new Date(Date.now() + 120 * DAY).toISOString();

const rootPf = await dav('PROPFIND', ROOT, { body: PROPFIND(['d:current-user-principal']), headers: { Depth: '0' } });
const principal = el(el(rootPf.text, 'current-user-principal') ?? '', 'href');
const prinPf = await dav('PROPFIND', abs(principal.trim()), { body: PROPFIND(['c:calendar-home-set', 'c:calendar-user-address-set']), headers: { Depth: '0' } });
for (const href of elAll(el(prinPf.text, 'calendar-user-address-set') ?? '', 'href')) ownAddresses.add(bareAddress(decodeXmlText(href)));
const home = abs(el(el(prinPf.text, 'calendar-home-set') ?? '', 'href').trim());

const homePf = await dav('PROPFIND', home, {
  body: PROPFIND(['d:resourcetype']),
  headers: { Depth: '1' },
});
const collections = [];
for (const block of responses(homePf.text)) {
  const href = (el(block, 'href') ?? '').trim();
  if (!href || abs(href) === home) continue;
  if (!/calendar[\s/>]/.test(el(block, 'resourcetype') ?? '')) continue;
  collections.push(abs(href));
}
console.log(`Calendar collections: ${collections.length}`);
console.log(`Window: ${windowStart} .. ${windowEnd}`);
console.log(`Matching SUMMARY substrings: ${WANTED.map(w => JSON.stringify(w)).join(', ')}`);

const found = [];
for (const [i, url] of collections.entries()) {
  const res = await dav('REPORT', url, { body: queryXml(windowStart, windowEnd), headers: { Depth: '1' } });
  for (const block of responses(res.text)) {
    const data = decodeXmlText(el(block, 'calendar-data') ?? '');
    if (holdsWanted(data, WANTED)) found.push({ calendar: i + 1, data });
  }
}

console.log(`\nMatched resources: ${found.length}\n`);
for (const f of found) {
  console.log('='.repeat(70));
  console.log(`calendar ${f.calendar}`);
  console.log('-'.repeat(70));
  console.log(printable(f.data, WANTED));
  console.log('');
}
