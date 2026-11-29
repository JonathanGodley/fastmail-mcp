// What this probe settles (#146)
// ------------------------------
// delete_calendar_event with `occurrence` writes one EXDATE into a repeating event under
// If-Match, then confirms with an expand read of the window around the occurrence (the
// occurrence +/- 14 hours). No other probe writes an EXDATE. Run through the BUILT server:
//
//   1. A middle occurrence of a weekly series bounded by UNTIL: expected to succeed and be
//      confirmed ("One occurrence deleted ..."), with the EXDATE in the stored bytes.
//   2. The LAST occurrence of that series (case W4 in #146): the series' stored span, DTSTART to
//      UNTIL plus the duration, ends inside the confirming read's window. Upstream Cyrus matches
//      such a resource on its span without expanding it, so the read may hold the resource with
//      no VEVENT, which the tool reports as NOT CONFIRMED after a write that worked. RECORDs the
//      tool's answer exactly; checks that the EXDATE landed.
//   3. A second series whose first occurrence is already excluded by a stored EXDATE: deleting a
//      middle occurrence must refuse and write nothing. RECORDs which refusal it gives (the
//      "does not list the first occurrence" explanation, or "the answer holds the series without
//      any event data"); checks that the stored bytes are unchanged.
//
// The probe sends its own expand REPORT over the window the tool reads: before any write, around
// 14 Jun and 28 Jun on the UNTIL series and around 7 Jun (its first occurrence) on the
// first-excluded series; and after the writes in 1 and 2, around the occurrence deleted. Stage 3
// makes no read of its own. Each RECORDs whether the resource is named and, per propstat, its status and whether
// calendar-data is absent, self-closed, empty or text (and its VEVENT count). Those separate the
// two cases a fix has to keep apart: data holding no VEVENT, and a failed calendar-data property.
//
// Why raw PUT: this server cannot create a repeating event, so both series are PUT over bare
// `fetch`. Times are Australia/Sydney in June 2027 (standard time, no transition nearby), with a
// matching VTIMEZONE, the shape the Fastmail client writes.
//
// Writes: one temporary collection made by MKCALENDAR (no fallback to a real calendar) holding
// the two synthetic series (no attendees or organizer, so nothing is mailed); the finally block
// deletes the collection, which takes both series with it. Output is PASS/FAIL/RECORD lines,
// tool result text with the resource url and the account name removed, the invented UIDs, and
// EXDATE values; never previousICalendar.
//
// Run: python scripts/probes/run-probe.py calendar-occurrence-delete.smoke.mjs   (build first)
// Requires FASTMAIL_API_TOKEN plus FASTMAIL_CALDAV_USERNAME/PASSWORD.
import { createClient } from '../mcp-harness.mjs';
import { makeChecker } from './probelib.mjs';

const USERNAME = process.env.FASTMAIL_CALDAV_USERNAME;
const PASSWORD = process.env.FASTMAIL_CALDAV_PASSWORD;
if (!USERNAME || !PASSWORD) {
  console.error('FAIL  FASTMAIL_CALDAV_USERNAME / FASTMAIL_CALDAV_PASSWORD not set.');
  console.error('      Run through: python scripts/probes/run-probe.py calendar-occurrence-delete.smoke.mjs');
  process.exit(1);
}

const { check, failures } = makeChecker();
const record = (label, extra) => console.log(`RECORD ${label} — ${extra}`);

const ROOT = 'https://caldav.fastmail.com/dav/';
const AUTH = 'Basic ' + Buffer.from(`${USERNAME}:${PASSWORD}`).toString('base64');
const redact = s => String(s)
  .split(USERNAME).join('<account>')
  .split(encodeURIComponent(USERNAME)).join('<account>')
  .replace(/[^\s"'<>()]+@[^\s"'<>()]+/g, m => (m.endsWith('@probe.invalid') ? m : '<address>'));
// The tool names the resource url, which embeds the account's address.
const toolLine = s => redact(String(s).replace(/, resource url: "[^"]*"/g, ''));

async function dav(method, url, { body, headers = {} } = {}) {
  const res = await fetch(url, {
    method,
    headers: {
      Authorization: AUTH,
      ...(body !== undefined ? { 'Content-Type': headers['Content-Type'] ?? 'text/xml;charset=UTF-8' } : {}),
      ...headers,
    },
    body,
  });
  return { status: res.status, statusText: res.statusText, text: await res.text() };
}

const elRe = (name, flags = '') =>
  new RegExp(`<(?:[\\w-]+:)?${name}(?:\\s[^>]*)?>([\\s\\S]*?)<\\/(?:[\\w-]+:)?${name}>`, flags);
const el = (xml, name) => xml.match(elRe(name))?.[1];
const elAll = (xml, name) => [...xml.matchAll(elRe(name, 'g'))].map(m => m[1]);
const abs = href => new URL(href, ROOT).href;
const unescapeXml = s => s
  .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"')
  .replace(/&#(\d+);/g, (_, n) => String.fromCharCode(+n)).replace(/&amp;/g, '&');

async function discoverHome() {
  const PROPFIND = props =>
    `<?xml version="1.0" encoding="utf-8"?>\n<d:propfind xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav">` +
    `<d:prop>${props.map(p => `<${p}/>`).join('')}</d:prop></d:propfind>`;
  const rootPf = await dav('PROPFIND', ROOT, { body: PROPFIND(['d:current-user-principal']), headers: { Depth: '0' } });
  const principal = el(el(rootPf.text, 'current-user-principal') ?? '', 'href');
  if (!principal) throw new Error(`could not read current-user-principal (HTTP ${rootPf.status})`);
  const prinPf = await dav('PROPFIND', abs(principal.trim()), { body: PROPFIND(['c:calendar-home-set']), headers: { Depth: '0' } });
  const home = el(el(prinPf.text, 'calendar-home-set') ?? '', 'href');
  if (!home) throw new Error(`could not read calendar-home-set (HTTP ${prinPf.status})`);
  return abs(home.trim());
}

const VTIMEZONE_SYDNEY = [
  'BEGIN:VTIMEZONE', 'TZID:Australia/Sydney',
  'BEGIN:STANDARD', 'DTSTART:19700405T030000', 'RRULE:FREQ=YEARLY;BYMONTH=4;BYDAY=1SU',
  'TZOFFSETFROM:+1100', 'TZOFFSETTO:+1000', 'TZNAME:AEST', 'END:STANDARD',
  'BEGIN:DAYLIGHT', 'DTSTART:19701004T020000', 'RRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=1SU',
  'TZOFFSETFROM:+1000', 'TZOFFSETTO:+1100', 'TZNAME:AEDT', 'END:DAYLIGHT',
  'END:VTIMEZONE',
];

// Mondays 7, 14, 21 and 28 June 2027 at 10:00 AEST (+10:00), one hour each. UNTIL is the last
// occurrence's own instant (inclusive), so the stored span ends at 28 Jun 01:00Z, one hour into
// the window the tool reads around the last occurrence (28 Jun 00:00Z +/- 14 h).
const STAMP = Date.now();
const DTSTAMP = new Date().toISOString().slice(0, 19).replace(/[-:]/g, '') + 'Z';
const RRULE = 'RRULE:FREQ=WEEKLY;UNTIL=20270628T000000Z';
const series = (uid, summary, extra = []) => [
  'BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//fastmail-mcp//probe-146//EN', 'CALSCALE:GREGORIAN',
  ...VTIMEZONE_SYDNEY,
  'BEGIN:VEVENT', `UID:${uid}`, `DTSTAMP:${DTSTAMP}`,
  'DTSTART;TZID=Australia/Sydney:20270607T100000', 'DTEND;TZID=Australia/Sydney:20270607T110000',
  RRULE, ...extra, `SUMMARY:${summary}`, 'END:VEVENT', 'END:VCALENDAR',
].join('\r\n') + '\r\n';

const UNTIL_UID = `probe-146-until-${STAMP}@probe.invalid`;
const FIRSTX_UID = `probe-146-firstx-${STAMP}@probe.invalid`;
const UNTIL_BODY = series(UNTIL_UID, 'probe-146 weekly series bounded by UNTIL');
const FIRSTX_BODY = series(FIRSTX_UID, 'probe-146 weekly series, first occurrence excluded',
  ['EXDATE;TZID=Australia/Sydney:20270607T100000']);

// The occurrence instants (UTC) the tool's window is centred on.
const AT = { jun07: '2027-06-07T00:00:00Z', jun14: '2027-06-14T00:00:00Z', jun28: '2027-06-28T00:00:00Z' };
const HALF_WINDOW_MS = 14 * 60 * 60 * 1000; // MAX_UTC_OFFSET_MS in src/caldav-client.ts
const davInstant = ms => `${new Date(ms).toISOString().slice(0, 19).replace(/[-:]/g, '')}Z`;

// The same expand calendar-query the tool sends, over the tool's window; reports the shape of
// the one response for `resourceUrl`.
async function expandShape(calendarUrl, resourceUrl, centreIso) {
  const centre = Date.parse(centreIso);
  const start = davInstant(centre - HALF_WINDOW_MS);
  const end = davInstant(centre + HALF_WINDOW_MS);
  const body = `<?xml version="1.0" encoding="utf-8"?>\n` +
    `<c:calendar-query xmlns:c="urn:ietf:params:xml:ns:caldav" xmlns:d="DAV:">` +
    `<d:prop><d:getetag/><c:calendar-data><c:expand start="${start}" end="${end}"/></c:calendar-data></d:prop>` +
    `<c:filter><c:comp-filter name="VCALENDAR"><c:comp-filter name="VEVENT">` +
    `<c:time-range start="${start}" end="${end}"/></c:comp-filter></c:comp-filter></c:filter></c:calendar-query>`;
  const res = await dav('REPORT', calendarUrl, { body, headers: { Depth: '1' } });
  const wanted = decodeURIComponent(new URL(resourceUrl).pathname);
  const own = elAll(res.text, 'response').find(r => {
    const href = (el(r, 'href') ?? '').trim();
    return href && decodeURIComponent(new URL(href, ROOT).pathname) === wanted;
  });
  if (!own) return `HTTP ${res.status}; resource not named`;
  // Per propstat: its status, and calendar-data as absent, self-closed, empty or text. A
  // self-closed element under a 404 is a failed property; text with no VEVENT is an emptied window.
  const parts = [];
  for (const stat of elAll(own, 'propstat')) {
    const code = (el(stat, 'status') ?? '').trim().replace(/^HTTP\/\S+\s+/, '');
    const prop = el(stat, 'prop') ?? '';
    const raw = el(prop, 'calendar-data');
    let shape;
    if (raw !== undefined) {
      const data = unescapeXml(raw);
      if (!data.trim()) shape = 'empty';
      else {
        const comps = (data.match(/^BEGIN:[A-Z-]+\r?$/gm) ?? []).map(l => l.trim().slice(6));
        const rids = (data.match(/^RECURRENCE-ID[;:].*$/gm) ?? []).map(l => l.replace(/\r$/, ''));
        shape = `text, ${comps.filter(x => x === 'VEVENT').length} VEVENT(s), components ${comps.join(',')}` +
          (rids.length ? `, ${rids.join(' | ')}` : '');
      }
    } else if (/<(?:[\w-]+:)?calendar-data(?:\s[^>]*)?\/>/.test(prop)) shape = 'self-closed';
    else shape = 'absent';
    parts.push(`propstat ${code || '(no status)'}: calendar-data ${shape}`);
  }
  return `HTTP ${res.status}; resource named; ${parts.join('; ') || 'no propstat'}`;
}

// Stored bytes and their EXDATE lines, unfolded.
async function stored(url) {
  const got = await dav('GET', url);
  const exdates = got.text.replace(/\r\n[ \t]/g, '').split(/\r?\n/).filter(l => /^EXDATE[;:]/.test(l));
  return { status: got.status, text: got.text, exdates };
}

let tempCalendarUrl = null;
let c;
// A refusal reaches the harness as a JSON-RPC error (the call rejects) or as an isError result.
const deleteOccurrence = async (eventId, occurrence) => {
  try {
    const r = await c.call('delete_calendar_event', { eventId, occurrence });
    return { refused: !!r.isError, text: r.content?.[0]?.text ?? '', hasPrevious: (r.content?.[1]?.text ?? '').includes('previousICalendar') };
  } catch (err) {
    const m = /^JSON-RPC error: (.*)$/s.exec(err.message);
    let msg = err.message;
    try { if (m) msg = JSON.parse(m[1]).message ?? msg; } catch { /* keep the raw message */ }
    return { refused: true, text: msg, hasPrevious: false };
  }
};
// Each stage runs on its own, so a failure in one does not skip the next.
const stage = async (label, fn) => {
  try { await fn(); } catch (err) { check(`${label}: ran to its end`, false, redact(err?.message ?? String(err)).slice(0, 240)); }
};

try {
  const homeUrl = await discoverHome();
  const calendarUrl = new URL(`probe-146-${STAMP}/`, homeUrl).href;
  const mk = await dav('MKCALENDAR', calendarUrl, {
    body: `<?xml version="1.0" encoding="utf-8"?>\n` +
      `<c:mkcalendar xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav"><d:set><d:prop>` +
      `<d:displayname>probe-146 temporary</d:displayname>` +
      `<c:supported-calendar-component-set><c:comp name="VEVENT"/></c:supported-calendar-component-set>` +
      `</d:prop></d:set></c:mkcalendar>`,
  });
  const mkOk = mk.status >= 200 && mk.status < 300;
  check('MKCALENDAR accepted (never falls back to a real calendar)', mkOk, `HTTP ${mk.status} ${mk.statusText}`);
  if (!mkOk) throw new Error('stopping: no isolated collection to write into');
  tempCalendarUrl = calendarUrl;

  const untilUrl = new URL(`probe-146-until-${STAMP}.ics`, calendarUrl).href;
  const firstxUrl = new URL(`probe-146-firstx-${STAMP}.ics`, calendarUrl).href;
  for (const [label, url, body] of [['UNTIL series', untilUrl, UNTIL_BODY], ['first-excluded series', firstxUrl, FIRSTX_BODY]]) {
    const put = await dav('PUT', url, { body, headers: { 'Content-Type': 'text/calendar; charset=utf-8', 'If-None-Match': '*' } });
    check(`PUT accepted: ${label}`, put.status >= 200 && put.status < 300, `HTTP ${put.status} ${put.statusText}`);
  }
  console.log(`UNTIL series UID ${UNTIL_UID}; first-excluded series UID ${FIRSTX_UID}`);
  record('expand read around 14 Jun, UNTIL series, before any write', await expandShape(calendarUrl, untilUrl, AT.jun14));
  record('expand read around 28 Jun, UNTIL series, before any write', await expandShape(calendarUrl, untilUrl, AT.jun28));
  record('expand read around 7 Jun, first-excluded series', await expandShape(calendarUrl, firstxUrl, AT.jun07));

  // Started after the PUTs, so the server's first calendar listing already holds the collection.
  c = createClient({ env: process.env });
  await c.init();

  // --- 1. a middle occurrence -----------------------------------------------------------
  await stage('middle occurrence', async () => {
    const r = await deleteOccurrence(UNTIL_UID, '2027-06-14T10:00:00');
    console.log(`  tool: ${toolLine(r.text)}`);
    check('middle occurrence: deleted and confirmed', !r.refused && r.text.startsWith('One occurrence deleted'));
    check('middle occurrence: the result carries previousICalendar', r.hasPrevious);
    const s = await stored(untilUrl);
    console.log(`  stored EXDATE lines: ${s.exdates.join(' | ') || '(none)'}`);
    check('middle occurrence: the EXDATE for 14 Jun 10:00 landed', s.exdates.some(l => l.includes('20270614T100000')));
    record('expand read around 14 Jun after the write', await expandShape(calendarUrl, untilUrl, AT.jun14));
  });

  // --- 2. the last occurrence of the UNTIL series (W4) ----------------------------------
  await stage('last occurrence (W4)', async () => {
    const r = await deleteOccurrence(UNTIL_UID, '2027-06-28T10:00:00');
    const head = r.refused ? 'REFUSED' : r.text.startsWith('One occurrence deleted') ? 'confirmed'
      : r.text.startsWith('NOT CONFIRMED') ? 'NOT CONFIRMED' : r.text.startsWith('NOT REMOVED') ? 'NOT REMOVED' : 'other';
    record('last occurrence (W4): tool outcome', head);
    console.log(`  tool: ${toolLine(r.text)}`);
    const s = await stored(untilUrl);
    console.log(`  stored EXDATE lines: ${s.exdates.join(' | ') || '(none)'}`);
    check('last occurrence (W4): the EXDATE for 28 Jun 10:00 landed', s.exdates.some(l => l.includes('20270628T100000')));
    record('expand read around 28 Jun after the write (W4 shape)', await expandShape(calendarUrl, untilUrl, AT.jun28));
  });

  // --- 3. a series whose first occurrence is excluded -----------------------------------
  await stage('first-excluded series', async () => {
    const before = await stored(firstxUrl);
    const r = await deleteOccurrence(FIRSTX_UID, '2027-06-14T10:00:00');
    const head = !r.refused ? 'NOT REFUSED'
      : r.text.includes('without any event data') ? 'refused: "the answer holds the series without any event data"'
        : r.text.includes('does not list the first occurrence') ? 'refused: "does not list the first occurrence"'
          : 'refused: other';
    record('first-excluded series: tool outcome', head);
    console.log(`  tool: ${toolLine(r.text)}`);
    check('first-excluded series: refused', r.refused);
    const after = await stored(firstxUrl);
    console.log(`  stored EXDATE lines: ${after.exdates.join(' | ') || '(none)'}`);
    check('first-excluded series: the stored bytes are unchanged', after.status === 200 && after.text === before.text);
  });
} catch (err) {
  check('probe ran to completion', false, redact(err?.message ?? String(err)).slice(0, 240));
} finally {
  if (c) c.close();
  if (tempCalendarUrl) {
    const del = await dav('DELETE', tempCalendarUrl);
    check('cleanup: the temporary collection is deleted', del.status >= 200 && del.status < 300, `HTTP ${del.status} ${del.statusText}`);
  }
}

console.log(`\n${failures() === 0 ? 'ALL CHECKS PASSED' : `${failures()} CHECK(S) FAILED`}`);
process.exit(failures() === 0 ? 0 : 1);
