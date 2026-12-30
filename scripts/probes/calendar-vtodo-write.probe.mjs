// What this probe settles
// -----------------------
// #197: whether Fastmail's CalDAV server can hold a task list a client makes itself. The read-only
// probe (calendar-component-set.probe.mjs) found every calendar collection declaring VEVENT only.
// A one-off read recorded on #197 (comment of 2026-12-29) found no VTODO stored anywhere and
// nothing on the calendar home saying what a new collection may hold. The rest needs a write:
//
//   1. MKCALENDAR of a collection whose supported-calendar-component-set is VTODO alone is accepted;
//   2. the collection then declares that set;
//   3. a VTODO with a timed DUE is stored;
//   4. and read back as sent (each sent line SAME, DIFFERENT or DROPPED, each other stored line ADDED);
//   5. a PUT with If-Match on the current ETag marks it completed, and one with a stale ETag is refused;
//   6. a calendar-query with a VTODO comp-filter finds it (a VEVENT filter, the control, must not), a
//      time-range inside the VTODO filter follows DUE, and the collection's sync-token and ctag move
//      with each write, a sync-collection REPORT from an older token naming the changed resource;
//   7. the collection deletes, and the calendar home holds as many entries as before.
//
// SAFETY. Raw CalDAV over bare `fetch`: no tsdav, not the built server. Everything is written into one
// collection minted by MKCALENDAR under a `probe-vtodo-` path segment directly in the calendar home;
// if MKCALENDAR is refused the probe retries once with the same VTODO-only set and no display name,
// then stops, and never writes into an existing calendar. The `finally` deletes the collection (only
// a URL that passes the minted-path test) and confirms it gone. The task has no ATTENDEE, ORGANIZER
// or VALARM, so nothing is mailed and nothing alerts. Redirects are not followed and credentials go
// only to the CalDAV origin.
//
// OUTPUT is statuses, booleans, counts, component and property names, and the probe's own invented
// lines. No href, ETag, sync-token, ctag or login is printed; server error text goes through redact.
// A `MEASURED` line is a fact about Fastmail and never fails the run.
//
// RESULT, 2026-12-30: this probe's row in README.md, and "The platform: what a task collection
// declares" in docs/fastmail-action-availability.md.
//
// Run: python scripts/probes/run-probe.py calendar-vtodo-write.probe.mjs

import { makeChecker, makeRedact, mintedPath } from './probelib.mjs';

const USERNAME = process.env.FASTMAIL_CALDAV_USERNAME;
const PASSWORD = process.env.FASTMAIL_CALDAV_PASSWORD;

if (!USERNAME || !PASSWORD) {
  console.error('FAIL  FASTMAIL_CALDAV_USERNAME / FASTMAIL_CALDAV_PASSWORD not set.');
  console.error('      Run through: python scripts/probes/run-probe.py calendar-vtodo-write.probe.mjs');
  process.exit(1);
}

const ROOT = 'https://caldav.fastmail.com/dav/';
const ORIGIN = new URL(ROOT).origin;
const AUTH = 'Basic ' + Buffer.from(`${USERNAME}:${PASSWORD}`).toString('base64');
const redact = makeRedact(USERNAME);

const PREFIX = 'probe-vtodo-';
const minted = mintedPath(PREFIX);
// The path segment is the probe's own constant, so it is what is printed if a manual delete is needed.
const SEGMENT = minted.mintedSegment();
const DISPLAY_NAME = 'MCP probe VTODO scratch (temporary, safe to delete)';
const UID = `${SEGMENT}@probe.invalid`;

const { check, failures } = makeChecker();
const measured = line => console.log(`MEASURED ${line}`);

async function dav(method, url, { body, headers = {} } = {}) {
  if (new URL(url).origin !== ORIGIN) throw new Error('refused: a URL on another origin');
  const res = await fetch(url, {
    method,
    redirect: 'manual',
    signal: AbortSignal.timeout(30000),
    headers: {
      Authorization: AUTH,
      ...(body !== undefined ? { 'Content-Type': 'text/xml;charset=UTF-8' } : {}),
      ...headers,
    },
    body,
  });
  return { status: res.status, etag: res.headers.get('etag') ?? undefined, text: await res.text() };
}

const elRe = name => new RegExp(String.raw`<(?:[\w-]+:)?${name}(?:\s[^>]*)?>([\s\S]*?)<\/(?:[\w-]+:)?${name}>`, 'g');
const el = (xml, name) => [...xml.matchAll(elRe(name))][0]?.[1];
const elAll = (xml, name) => [...xml.matchAll(elRe(name))].map(m => m[1]);
const abs = href => new URL(href.trim(), ROOT).href;
const escapeXml = s => s.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');
const unescapeXml = s => s
  .replaceAll(/<!\[CDATA\[([\s\S]*?)\]\]>/g, '$1')
  .replaceAll('&lt;', '<').replaceAll('&gt;', '>').replaceAll('&quot;', '"').replaceAll('&apos;', "'")
  .replaceAll(/&#(\d+);/g, (_, n) => String.fromCodePoint(+n))
  .replaceAll(/&#x([0-9a-f]+);/gi, (_, n) => String.fromCodePoint(Number.parseInt(n, 16)))
  .replaceAll('&amp;', '&');
const ok2xx = r => r.status >= 200 && r.status < 300;

const NS = 'xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav" xmlns:cs="http://calendarserver.org/ns/"';
const PROPFIND = props => {
  const tags = props.map(p => '<' + p + '/>').join('');
  return `<?xml version="1.0" encoding="utf-8"?>\n<d:propfind ${NS}><d:prop>${tags}</d:prop></d:propfind>`;
};

/** The props of a Depth 0 PROPFIND answer that came back in a 200 propstat, joined. */
function okProps(xml) {
  return elAll(xml, 'propstat')
    .filter(stat => /\s200\s/.test(` ${(el(stat, 'status') ?? '').trim()} `))
    .map(stat => el(stat, 'prop') ?? '').join('');
}

const compNames = setXml => [...setXml.matchAll(/<(?:[\w-]+:)?comp\b[^>]*\bname\s*=\s*["']([^"']*)["']/g)].map(m => m[1]);

/** What a refusal says: the precondition element's name and the body's own words, redacted and capped. */
function refusalWords(body) {
  const inner = el(body, 'error');
  const name = inner?.match(/<(?:[\w-]+:)?([\w-]+)[\s/>]/)?.[1];
  // Redacted before it is cut: a login cut in two would not match.
  const words = redact(body.replaceAll(/<[^<>]*>/g, ' ').split(/\s/).filter(Boolean).join(' ')).slice(0, 200);
  return `precondition: ${name ? redact(name) : '(none)'}; body text: ${words || '(empty)'}`;
}

async function discoverHome() {
  const rootPf = await dav('PROPFIND', ROOT, { body: PROPFIND(['d:current-user-principal']), headers: { Depth: '0' } });
  const principal = el(el(rootPf.text, 'current-user-principal') ?? '', 'href');
  if (!principal) throw new Error(`could not read current-user-principal (HTTP ${rootPf.status})`);
  const prinPf = await dav('PROPFIND', abs(principal), { body: PROPFIND(['c:calendar-home-set']), headers: { Depth: '0' } });
  const home = el(el(prinPf.text, 'calendar-home-set') ?? '', 'href');
  if (!home) throw new Error(`could not read calendar-home-set (HTTP ${prinPf.status})`);
  return abs(home);
}

/** How many entries the calendar home lists at Depth 1, the home itself included. */
async function homeEntryCount(homeUrl) {
  const pf = await dav('PROPFIND', homeUrl, { body: PROPFIND(['d:resourcetype']), headers: { Depth: '1' } });
  if (pf.status !== 207) throw new Error(`calendar home listing: HTTP ${pf.status}`);
  return elAll(pf.text, 'response').length;
}

/** The collection's sync-token and ctag; held in memory and compared, never printed. */
async function collectionState(url) {
  const pf = await dav('PROPFIND', url, { body: PROPFIND(['d:sync-token', 'cs:getctag']), headers: { Depth: '0' } });
  const props = okProps(pf.text);
  const token = el(props, 'sync-token');
  const ctag = el(props, 'getctag');
  return { token: token && unescapeXml(token.trim()), ctag: ctag?.trim() };
}

const fmtUtc = d => d.toISOString().slice(0, 19).replace(/[-:]/g, '') + 'Z';
const DTSTAMP = fmtUtc(new Date());
const DUE_LINE = 'DUE;TZID=Australia/Sydney:20360312T093000';
const DUE_LINE_UTC = 'DUE:20360311T223000Z';

function todo({ due, completed }) {
  return [
    'BEGIN:VCALENDAR',
    'VERSION:2.0',
    'PRODID:-//fastmail-mcp//probe vtodo//EN',
    'BEGIN:VTODO',
    `UID:${UID}`,
    `DTSTAMP:${DTSTAMP}`,
    'SUMMARY:MCP probe invented task',
    due,
    ...(completed
      ? ['STATUS:COMPLETED', `COMPLETED:${completed}`, 'PERCENT-COMPLETE:100', 'SEQUENCE:1']
      : ['STATUS:NEEDS-ACTION']),
    'END:VTODO',
    'END:VCALENDAR',
    '',
  ].join('\r\n');
}

const linesOf = ics => ics.replace(/\r?\n[ \t]/g, '').split(/\r?\n/).filter(Boolean);
const keyOf = line => (/^(BEGIN|END):/.test(line) ? line : line.match(/^[^;:]+/)?.[0] ?? line);

/** Each sent line against the stored record, and the names of the stored lines nothing sent accounts for. */
function compare(sent, stored) {
  const storedLines = linesOf(stored);
  const sentLines = linesOf(sent);
  const out = { same: 0, different: [], dropped: [], added: [] };
  for (const line of sentLines) {
    if (storedLines.includes(line)) out.same++;
    else {
      const other = storedLines.find(l => keyOf(l) === keyOf(line));
      if (other) out.different.push(`${line}  ->  ${redact(other)}`);
      else out.dropped.push(line);
    }
  }
  const sentKeys = new Set(sentLines.map(keyOf));
  out.added = storedLines.filter(l => !sentKeys.has(keyOf(l))).map(keyOf);
  return { ...out, total: sentLines.length };
}

function report(label, c) {
  console.log(`  ${label}: SAME ${c.same} of ${c.total}; DIFFERENT ${c.different.length}; DROPPED ${c.dropped.length}; ADDED ${c.added.length}`);
  for (const d of c.different) console.log(`    DIFFERENT ${d}`);
  for (const d of c.dropped) console.log(`    DROPPED   ${d}`);
  if (c.added.length) console.log(`    ADDED (names only) ${c.added.join(', ')}`);
}

const calendarQuery = (comp, inner = '') =>
  `<?xml version="1.0" encoding="utf-8"?>\n<c:calendar-query ${NS}><d:prop><d:getetag/></d:prop><c:filter>` +
  `<c:comp-filter name="VCALENDAR"><c:comp-filter name="${comp}">${inner}</c:comp-filter></c:comp-filter>` +
  `</c:filter></c:calendar-query>`;

async function queryCount(url, comp, inner) {
  const r = await dav('REPORT', url, { body: calendarQuery(comp, inner), headers: { Depth: '1' } });
  return { status: r.status, count: r.status === 207 ? elAll(r.text, 'response').length : undefined };
}

async function syncFrom(url, token) {
  const body = `<?xml version="1.0" encoding="utf-8"?>\n<d:sync-collection ${NS}><d:sync-token>${escapeXml(token)}</d:sync-token>` +
    `<d:sync-level>1</d:sync-level><d:prop><d:getetag/></d:prop></d:sync-collection>`;
  const r = await dav('REPORT', url, { body, headers: { Depth: '0' } });
  return { status: r.status, count: r.status === 207 ? elAll(r.text, 'response').length : undefined };
}

const mkcalendarBody = withName =>
  `<?xml version="1.0" encoding="utf-8"?>\n<c:mkcalendar ${NS}><d:set><d:prop>` +
  (withName ? `<d:displayname>${escapeXml(DISPLAY_NAME)}</d:displayname>` : '') +
  `<c:supported-calendar-component-set><c:comp name="VTODO"/></c:supported-calendar-component-set>` +
  `</d:prop></d:set></c:mkcalendar>`;

const exists = async url => (await dav('PROPFIND', url, { body: PROPFIND(['d:resourcetype']), headers: { Depth: '0' } })).status;

let collectionUrl = null;
let homeUrl = null;
let entriesBefore;
let cleanupFailed = false;

/** Deletes the scratch collection, only at a URL that passes the minted-path test, and confirms it gone. */
async function cleanup() {
  if (!collectionUrl || !minted.isMintedUnder(collectionUrl, ROOT, homeUrl)) return;
  // The DELETE goes first and unconditionally: a read that failed before it would leave the collection.
  const del = await dav('DELETE', collectionUrl);
  const after = await exists(collectionUrl);
  check('7. the scratch collection is gone', after === 404, `DELETE ${del.status}, PROPFIND after ${after}`);
  if (after !== 404) {
    cleanupFailed = true;
    console.log(`  LEFT BEHIND: the calendar collection with path segment ${SEGMENT} in the calendar home, display name "${DISPLAY_NAME}"`);
  }
  // Caught here: by now the collection's fate is known, and the caller's catch reads a throw as unknown.
  try {
    const entriesAfter = await homeEntryCount(homeUrl);
    check('7. the calendar home lists as many entries as before the run', entriesAfter === entriesBefore,
      `before ${entriesBefore}, after ${entriesAfter}`);
  } catch (err) {
    check('7. the calendar home could be listed after the delete', false, redact(err?.message ?? String(err)));
  }
}

try {
  homeUrl = await discoverHome();
  entriesBefore = await homeEntryCount(homeUrl);
  const candidateUrl = new URL(`${SEGMENT}/`, homeUrl).href;
  if (!minted.isMintedUnder(candidateUrl, ROOT, homeUrl)) throw new Error('the scratch URL is not directly under the calendar home');
  console.log(`Scratch collection path segment: ${SEGMENT} (display name "${DISPLAY_NAME}")`);

  // --- 1. MKCALENDAR, VTODO only ----------------------------------------------------------------
  // From here the finally block cleans up, whatever the answer: a refusal may still have made it.
  collectionUrl = candidateUrl;
  let mk = await dav('MKCALENDAR', candidateUrl, { body: mkcalendarBody(true) });
  check('1. MKCALENDAR with a VTODO-only component set is accepted', ok2xx(mk),
    ok2xx(mk) ? `HTTP ${mk.status}` : `HTTP ${mk.status}; ${refusalWords(mk.text)}`);
  if (!ok2xx(mk)) {
    const there = await exists(candidateUrl);
    console.log(`  after the refusal a PROPFIND of the scratch URL -> HTTP ${there}`);
    if (there === 404) {
      mk = await dav('MKCALENDAR', candidateUrl, { body: mkcalendarBody(false) });
      check('1 (retry). MKCALENDAR with the VTODO-only set and no display name is accepted', ok2xx(mk),
        ok2xx(mk) ? `HTTP ${mk.status}` : `HTTP ${mk.status}; ${refusalWords(mk.text)}`);
    }
    if (!ok2xx(mk)) throw new Error('stopping: no scratch collection to write into');
  }

  // --- 2. what it declares ------------------------------------------------------------------------
  const pf = await dav('PROPFIND', candidateUrl, {
    body: PROPFIND(['d:resourcetype', 'd:displayname', 'c:supported-calendar-component-set']), headers: { Depth: '0' },
  });
  const props = okProps(pf.text);
  const setXml = el(props, 'supported-calendar-component-set');
  const comps = setXml === undefined ? [] : compNames(setXml);
  const isCalendar = /<(?:[\w-]+:)?calendar[\s/>]/.test(el(props, 'resourcetype') ?? '');
  measured(`2. PROPFIND HTTP ${pf.status}: resourcetype has calendar=${isCalendar}; component set present=${setXml !== undefined}; components=[${comps.map(redact).join(',')}]; display name as sent=${unescapeXml((el(props, 'displayname') ?? '').trim()) === DISPLAY_NAME}`);
  check('2. the collection declares exactly VTODO', comps.length === 1 && comps[0] === 'VTODO');
  const s0 = await collectionState(candidateUrl);

  // --- 3. PUT one VTODO -----------------------------------------------------------------------------
  const resourceUrl = new URL(`${SEGMENT}.ics`, candidateUrl).href;
  const putTodo = body => dav('PUT', resourceUrl, { body, headers: { 'Content-Type': 'text/calendar; charset=utf-8', 'If-None-Match': '*' } });
  let due = DUE_LINE;
  let sent = todo({ due });
  let put = await putTodo(sent);
  check(`3. PUT of a VTODO with ${due} (no VTIMEZONE) is accepted`, ok2xx(put),
    ok2xx(put) ? `HTTP ${put.status}` : `HTTP ${put.status}; ${refusalWords(put.text)}`);
  if (!ok2xx(put)) {
    due = DUE_LINE_UTC;
    sent = todo({ due });
    put = await putTodo(sent);
    check(`3 (fallback). PUT of the same VTODO with ${due} is accepted`, ok2xx(put),
      ok2xx(put) ? `HTTP ${put.status}` : `HTTP ${put.status}; ${refusalWords(put.text)}`);
    if (!ok2xx(put)) throw new Error('stopping: the VTODO was not stored');
  }
  measured(`3. the PUT answer carries an ETag: ${put.etag !== undefined}`);

  // --- 4. read it back ------------------------------------------------------------------------------
  const got = await dav('GET', resourceUrl, { headers: { Accept: 'text/calendar' } });
  check('4. GET of the stored VTODO', got.status === 200, `HTTP ${got.status}`);
  const c1 = compare(sent, got.text);
  report('4. stored against sent', c1);
  check('4. every sent line is stored unchanged', c1.same === c1.total);
  const etag1 = put.etag ?? got.etag;
  measured(`4. the GET answer carries an ETag: ${got.etag !== undefined}; equal to the PUT's: ${put.etag === undefined ? 'n/a' : put.etag === got.etag}`);
  const s1 = await collectionState(candidateUrl);

  // --- 5. complete it, If-Match ---------------------------------------------------------------------
  if (!etag1) throw new Error('stopping: no ETag to send in If-Match');
  const done = todo({ due, completed: fmtUtc(new Date()) });
  const upd = await dav('PUT', resourceUrl, { body: done, headers: { 'Content-Type': 'text/calendar; charset=utf-8', 'If-Match': etag1 } });
  check('5. PUT of STATUS:COMPLETED with If-Match on the current ETag is accepted', ok2xx(upd),
    ok2xx(upd) ? `HTTP ${upd.status}` : `HTTP ${upd.status}; ${refusalWords(upd.text)}`);
  const got2 = await dav('GET', resourceUrl, { headers: { Accept: 'text/calendar' } });
  const c2 = compare(done, got2.text);
  report('5. stored against sent', c2);
  check('5. every sent line of the completed task is stored unchanged', got2.status === 200 && c2.same === c2.total);
  const etag2 = upd.etag ?? got2.etag;
  measured(`5. the ETag changed with the update: ${etag2 !== undefined && etag2 !== etag1}`);
  // The same body again under the ETag the update replaced: a server that honours If-Match refuses it.
  const stale = await dav('PUT', resourceUrl, { body: done, headers: { 'Content-Type': 'text/calendar; charset=utf-8', 'If-Match': etag1 } });
  check('5. a PUT with the stale ETag in If-Match is refused 412', stale.status === 412, `HTTP ${stale.status}`);
  const s2 = await collectionState(candidateUrl);

  // --- 6. queries and sync ----------------------------------------------------------------------------
  const qTodo = await queryCount(candidateUrl, 'VTODO');
  const qEvent = await queryCount(candidateUrl, 'VEVENT');
  check('6. calendar-query with a VTODO comp-filter finds the task', qTodo.count === 1, `HTTP ${qTodo.status}, ${qTodo.count} found`);
  check('6. calendar-query with a VEVENT comp-filter finds nothing (control)', qEvent.count === 0, `HTTP ${qEvent.status}, ${qEvent.count} found`);
  const qIn = await queryCount(candidateUrl, 'VTODO', '<c:time-range start="20360301T000000Z" end="20360401T000000Z"/>');
  const qOut = await queryCount(candidateUrl, 'VTODO', '<c:time-range start="20370301T000000Z" end="20370401T000000Z"/>');
  measured(`6. VTODO time-range covering DUE: HTTP ${qIn.status}, ${qIn.count} found; a year later: HTTP ${qOut.status}, ${qOut.count} found`);
  const qOpen = await queryCount(candidateUrl, 'VTODO',
    '<c:prop-filter name="COMPLETED"><c:is-not-defined/></c:prop-filter>');
  measured(`6. VTODO filter "COMPLETED is not defined" (open tasks only): HTTP ${qOpen.status}, ${qOpen.count} found (0 expected, the task is completed)`);

  measured(`6. sync-token read: after MKCALENDAR ${!!s0.token}, after the PUT ${!!s1.token}, after the update ${!!s2.token}; ` +
    `changed by the PUT: ${s0.token !== s1.token}; by the update: ${s1.token !== s2.token}`);
  measured(`6. ctag read: after MKCALENDAR ${!!s0.ctag}, after the PUT ${!!s1.ctag}, after the update ${!!s2.ctag}; ` +
    `changed by the PUT: ${s0.ctag !== s1.ctag}; by the update: ${s1.ctag !== s2.ctag}`);
  if (s0.token && s1.token && s2.token) {
    const y0 = await syncFrom(candidateUrl, s0.token);
    const y1 = await syncFrom(candidateUrl, s1.token);
    const y2 = await syncFrom(candidateUrl, s2.token);
    check('6. sync-collection from the token before the PUT names one changed resource', y0.count === 1, `HTTP ${y0.status}, ${y0.count} named`);
    check('6. sync-collection from the token before the update names one changed resource', y1.count === 1, `HTTP ${y1.status}, ${y1.count} named`);
    check('6. sync-collection from the current token names none', y2.count === 0, `HTTP ${y2.status}, ${y2.count} named`);
  } else {
    check('6. a sync-token was read at each point', false);
  }
} catch (err) {
  check('probe ran to completion', false, redact(err?.message ?? String(err)));
} finally {
  // --- 7. delete the scratch collection, and confirm ----------------------------------------------
  try {
    await cleanup();
  } catch (err) {
    cleanupFailed = true;
    console.log(`Cleanup FAILED: ${redact(err?.message ?? String(err))}`);
    console.log(`  POSSIBLY LEFT BEHIND: the calendar collection with path segment ${SEGMENT} in the calendar home, display name "${DISPLAY_NAME}"`);
  }
}

const verdict = failures() === 0 ? 'ALL CHECKS PASSED' : failures() + ' CHECK(S) FAILED';
console.log(`\n${verdict}${cleanupFailed ? ' — CLEANUP INCOMPLETE' : ''}`);
process.exit(failures() === 0 && !cleanupFailed ? 0 : 1);
