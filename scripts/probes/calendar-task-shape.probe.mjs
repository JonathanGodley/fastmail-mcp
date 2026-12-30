// What this probe settles
// -----------------------
// #197: whether Fastmail's CalDAV server stores a task in the shape the planned task tools will write.
// The two probes before it (calendar-vtodo-write, calendar-vtodo-repeat) sent a DUE later than DTSTART,
// or no DTSTART, and no VTIMEZONE. In one tasks-only scratch collection, by letter:
//
//   d. MKCALENDAR as tsdav's makeCalendar builds it, with a display name and a component set of VTODO
//      alone, is accepted; the collection declares exactly VTODO; whether the name reads back as sent;
//   a. a task whose DTSTART equals its DUE, in a named zone, is stored as sent: one-off, and weekly;
//   b. the zone's VTIMEZONE sent in the same record is stored as sent, for every timed task;
//   c. the same on a clock time that daylight saving skips in that zone;
//   e. a date-only DTSTART equal to its DUE; a weekly rule with a COUNT and one with an UNTIL, each on a
//      timed start and on a date-only one, whose UNTIL this server writes as a UTC date-time;
//   f. a task with neither DTSTART nor DUE;
//   done. the one-off of (a), rewritten with If-Match as completed, is stored as sent;
//   alarm. no stored task carries a VALARM, since none was sent;
//   cleanup. the collection deletes, and the calendar home lists the same entries as before.
//
// "Stored as sent": each sent line is SAME, DIFFERENT or DROPPED in the block it was sent in, and any
// DIFFERENT, DROPPED or missing block fails. A line or block the server ADDED is MEASURED only, but for a
// VALARM, and a DTSTART or DUE in f, which fail. The VTIMEZONE blocks are judged under b (under done for
// the rewrite) and every other block under the task's own letter. A refused timed task is sent once more
// without its VTIMEZONE, as a MEASURED line: the refusal still fails.
//
// The VTIMEZONE comes from src/vtimezone.ts and the RRULE line from src/caldav-client.ts, loaded from
// source through tsx, so no build is needed.
//
// tsdav's request body holds these elements: c:mkcalendar, d:set, d:prop, d:displayname,
// c:supported-calendar-component-set, c:comp. The run prints them again from the body it sent.
//
// SAFETY. MKCALENDAR goes through tsdav with this server's Basic credential and `redirect: 'error'`,
// but without its login(), so no service discovery runs; everything else is raw CalDAV over `fetch`,
// redirects not followed. Both go only to the CalDAV origin. Everything is written into one collection
// under a `probe-task-shape-` path segment directly in the calendar home; if creation is refused the
// probe stops, and it never writes into an existing calendar. The `finally` deletes the collection
// (only a URL that passes the minted-path test) and confirms it gone. No task has an ATTENDEE,
// ORGANIZER or VALARM, so nothing is mailed and nothing alerts; every date is in 2036.
//
// OUTPUT is statuses, booleans, counts, component and property names, the probe's own task labels and
// its own invented lines. No href, ETag or login is printed; server text goes through redact.
// A `MEASURED` line is a fact about Fastmail and never fails the run.
//
// RESULT, 2026-12-31: this probe's row in README.md, and "The platform: what a task collection declares" in
// docs/fastmail-action-availability.md.
//
// Run: python scripts/probes/run-probe.py calendar-task-shape.probe.mjs

import { makeCalendar } from 'tsdav';
import { tsImport } from 'tsx/esm/api';
import { makeChecker, makeRedact, mintedPath } from './probelib.mjs';

const USERNAME = process.env.FASTMAIL_CALDAV_USERNAME;
const PASSWORD = process.env.FASTMAIL_CALDAV_PASSWORD;

if (!USERNAME || !PASSWORD) {
  console.error('FAIL  FASTMAIL_CALDAV_USERNAME / FASTMAIL_CALDAV_PASSWORD not set.');
  console.error('      Run through: python scripts/probes/run-probe.py calendar-task-shape.probe.mjs');
  process.exit(1);
}

const ROOT = 'https://caldav.fastmail.com/dav/';
const ORIGIN = new URL(ROOT).origin;
const AUTH = 'Basic ' + Buffer.from(`${USERNAME}:${PASSWORD}`).toString('base64');
// The probe's own UIDs are at .invalid.
const redact = makeRedact(USERNAME, { keepInvalid: true });

const PREFIX = 'probe-task-shape-';
const minted = mintedPath(PREFIX);
// The path segment is the probe's own constant, so it is what is printed if a manual delete is needed.
const SEGMENT = minted.mintedSegment();
const DISPLAY_NAME = 'MCP probe task shape scratch (temporary, safe to delete)';

const { check, failures } = makeChecker();
const measured = line => console.log(`MEASURED ${line}`);

/** Every check of a lettered question, so that the run can end with one answer per letter. */
const answers = new Map(['a', 'b', 'c', 'd', 'e', 'f', 'done', 'alarm'].map(letter => [letter, []]));
function checkFor(letter, label, ok, extra) {
  answers.get(letter).push(ok);
  check(`${letter}. ${label}`, ok, extra);
}

/** The one way out to the network, for this probe's own requests and for tsdav's. */
async function guardedFetch(url, init) {
  if (new URL(url).origin !== ORIGIN) throw new Error('refused: a URL on another origin');
  return fetch(url, { ...init, signal: AbortSignal.timeout(30000) });
}

async function dav(method, url, { body, headers = {} } = {}) {
  const res = await guardedFetch(url, {
    method,
    redirect: 'manual',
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
const unescapeXml = s => s
  .replaceAll(/<!\[CDATA\[([\s\S]*?)\]\]>/g, '$1')
  .replaceAll('&lt;', '<').replaceAll('&gt;', '>').replaceAll('&quot;', '"').replaceAll('&apos;', "'")
  .replaceAll(/&#(\d+);/g, (_, n) => String.fromCodePoint(+n))
  .replaceAll(/&#x([0-9a-f]+);/gi, (_, n) => String.fromCodePoint(Number.parseInt(n, 16)))
  .replaceAll('&amp;', '&');
const ok2xx = r => r.status >= 200 && r.status < 300;

const NS = 'xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav"';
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
const answer = r => (ok2xx(r) ? `HTTP ${r.status}` : `HTTP ${r.status}; ${refusalWords(r.text)}`);

async function discoverHome() {
  const rootPf = await dav('PROPFIND', ROOT, { body: PROPFIND(['d:current-user-principal']), headers: { Depth: '0' } });
  const principal = el(el(rootPf.text, 'current-user-principal') ?? '', 'href');
  if (!principal) throw new Error(`could not read current-user-principal (HTTP ${rootPf.status})`);
  const prinPf = await dav('PROPFIND', abs(principal), { body: PROPFIND(['c:calendar-home-set']), headers: { Depth: '0' } });
  const home = el(el(prinPf.text, 'calendar-home-set') ?? '', 'href');
  if (!home) throw new Error(`could not read calendar-home-set (HTTP ${prinPf.status})`);
  return abs(home);
}

/** The hrefs the calendar home lists at Depth 1, the home itself included; compared, never printed. */
async function homeEntries(homeUrl) {
  const pf = await dav('PROPFIND', homeUrl, { body: PROPFIND(['d:resourcetype']), headers: { Depth: '1' } });
  if (pf.status !== 207) throw new Error(`calendar home listing: HTTP ${pf.status}`);
  return elAll(pf.text, 'response').map(r => (el(r, 'href') ?? '').trim()).sort((a, b) => a.localeCompare(b));
}

// --- the request create_task_list will send ---------------------------------------------------------
/** MKCALENDAR through tsdav. Also gives the names of the elements in the body it built. */
async function makeTaskList(url) {
  let elements = [];
  const [res] = await makeCalendar({
    url,
    props: {
      displayname: DISPLAY_NAME,
      'c:supported-calendar-component-set': { 'c:comp': { _attributes: { name: 'VTODO' } } },
    },
    headers: { authorization: AUTH },
    fetchOptions: { redirect: 'error' },
    fetch: (to, init) => {
      elements = [...init.body.matchAll(/<([\w:-]+)/g)].map(m => m[1]);
      return guardedFetch(to, init);
    },
  });
  return { status: res.status, text: typeof res.raw === 'string' ? res.raw : '', elements };
}

// --- the invented tasks -----------------------------------------------------------------------------
const ZONE = 'Australia/Sydney';
const START = '2036-02-05T09:00:00'; // a Tuesday
const compact = iso => iso.replaceAll(/[-:]/g, '');
const utcStamp = ms => compact(new Date(ms).toISOString().slice(0, 19)) + 'Z';

/** Every task sent, as { letter, label, what, spec }. Throws, before any request, if one cannot be built. */
async function buildCases() {
  const load = file => tsImport(`../../src/${file}`, import.meta.url);
  const { generateVTimezone, findTransitions, MAX_VTIMEZONE_SPAN_DAYS } = await load('vtimezone.ts');
  const { resolveCalendarInstantMs, zoneOffsetMsAt } = await load('coerce.ts');
  const { recurrenceRuleLine } = await load('caldav-client.ts');

  const instant = clock => resolveCalendarInstantMs(clock, ZONE);
  // The spans regenerateVTimezones gives an event: to the last occurrence, to the UNTIL, or for a rule
  // with no end as far as a definition may reach, flagged endless.
  const zoneLines = (fromMs, toMs, endless = false) => generateVTimezone(ZONE, fromMs, toMs, '\r\n', endless).split('\r\n');
  const timed = { start: START, zone: ZONE };
  const rule = (parts, from = timed) => recurrenceRuleLine({ frequency: 'weekly', ...parts }, from);
  const startMs = instant(START);
  const day = { start: START.slice(0, 10) };
  const onDay = { start: `;VALUE=DATE:${compact(day.start)}` };

  const jump = findTransitions(ZONE, Date.UTC(2036, 0, 1), Date.UTC(2037, 0, 1)).find(t => t.toOffsetMs > t.fromOffsetMs);
  if (!jump) throw new Error(`no change to daylight saving found in ${ZONE} in 2036`);
  // Halfway into the skipped stretch, on the clock that was running before it.
  const skippedMs = jump.utcMs + jump.fromOffsetMs + (jump.toOffsetMs - jump.fromOffsetMs) / 2;
  const skipped = new Date(skippedMs).toISOString().slice(0, 19);
  const exists = [jump.fromOffsetMs, jump.toOffsetMs].some(offset => zoneOffsetMsAt(skippedMs - offset, ZONE) === offset);
  if (exists) throw new Error(`${skipped} is not a clock time ${ZONE} skips`);
  console.log(`The clock time daylight saving skips in ${ZONE} in 2036, used for c: ${skipped}`);

  const at = clock => ({ start: `;TZID=${ZONE}:${compact(clock)}` });
  const end = days => startMs + days * 24 * 60 * 60 * 1000;
  return [
    { letter: 'a', label: 'once', what: 'a one-off task with DTSTART equal to DUE',
      spec: { ...at(START), zone: zoneLines(startMs, startMs) } },
    { letter: 'a', label: 'weekly', what: 'a weekly task with DTSTART equal to DUE',
      spec: { ...at(START), rule: rule({}), zone: zoneLines(startMs, end(MAX_VTIMEZONE_SPAN_DAYS), true) } },
    { letter: 'c', label: 'skipped', what: 'a task on a clock time daylight saving skips',
      spec: { ...at(skipped), zone: zoneLines(instant(skipped), instant(skipped)) } },
    { letter: 'e', label: 'date', what: 'a task with a date-only DTSTART equal to DUE',
      spec: onDay },
    { letter: 'e', label: 'datecount', what: 'a date-only weekly task with a COUNT',
      spec: { ...onDay, rule: rule({ count: 5 }, day) } },
    { letter: 'e', label: 'dateuntil', what: 'a date-only weekly task with an UNTIL',
      spec: { ...onDay, rule: rule({ until: '2036-03-04' }, day) } },
    { letter: 'e', label: 'count', what: 'a weekly task with a COUNT',
      spec: { ...at(START), rule: rule({ count: 5 }), zone: zoneLines(startMs, instant('2036-03-04T09:00:00')) } },
    { letter: 'e', label: 'until', what: 'a weekly task with an UNTIL',
      spec: { ...at(START), rule: rule({ until: '2036-03-04' }), zone: zoneLines(startMs, instant('2036-03-04T23:59:59')) } },
    { letter: 'f', label: 'undated', what: 'a task with no DTSTART and no DUE', spec: {} },
  ];
}

/** The whole record of one task. `start` is what follows both DTSTART and DUE. */
function record(label, { start, rule, zone = [] }, { done = false, sequence = 0 } = {}) {
  const now = utcStamp(Date.now());
  return [
    'BEGIN:VCALENDAR',
    'VERSION:2.0',
    'PRODID:-//fastmail-mcp//CalDAV//EN',
    ...zone,
    'BEGIN:VTODO',
    `UID:${SEGMENT}-${label}@probe.invalid`,
    `DTSTAMP:${now}`,
    `LAST-MODIFIED:${now}`,
    `SEQUENCE:${sequence}`,
    `SUMMARY:MCP probe invented task ${label}`,
    ...(start ? [`DTSTART${start}`, `DUE${start}`] : []),
    ...(rule ? [rule] : []),
    ...(done ? ['STATUS:COMPLETED', `COMPLETED:${now}`, 'PERCENT-COMPLETE:100'] : ['STATUS:NEEDS-ACTION']),
    'END:VTODO',
    'END:VCALENDAR',
    '',
  ].join('\r\n');
}

// --- sent against stored, block by block ------------------------------------------------------------
const linesOf = ics => ics.replace(/\r?\n[ \t]/g, '').split(/\r?\n/).filter(Boolean);
const nameOf = line => line.match(/^[^;:]+/)?.[0] ?? line;

/** Each block's own lines, keyed by its path below VCALENDAR (`VTIMEZONE/STANDARD`); a repeated path gets a count after it. */
function blocksOf(ics) {
  const out = new Map();
  const open = [];
  for (const line of linesOf(ics)) {
    if (line.startsWith('BEGIN:')) {
      const name = line.slice(6);
      const path = open.length > 1 ? `${open.at(-1)}/${name}` : name;
      let key = path;
      let n = 1;
      while (out.has(key)) {
        n++;
        key = `${path}#${n}`;
      }
      out.set(key, []);
      open.push(key);
    } else if (line.startsWith('END:')) {
      open.pop();
    } else {
      out.get(open.at(-1))?.push(line);
    }
  }
  return out;
}

/** The blocks whose key passes `inScope`, each line counted once. */
function compare(sent, stored, inScope) {
  const sentBlocks = new Map([...blocksOf(sent)].filter(([key]) => inScope(key)));
  const storedBlocks = new Map([...blocksOf(stored)].filter(([key]) => inScope(key)));
  const out = { same: 0, total: 0, different: [], dropped: [], added: [], missingBlocks: [], extraBlocks: [] };
  for (const [key, lines] of sentBlocks) {
    out.total += lines.length;
    const left = storedBlocks.get(key)?.slice();
    if (!left) { out.missingBlocks.push(key); continue; }
    const unmatched = [];
    for (const line of lines) {
      const at = left.indexOf(line);
      if (at < 0) unmatched.push(line);
      else { out.same++; left.splice(at, 1); }
    }
    for (const line of unmatched) {
      const at = left.findIndex(l => nameOf(l) === nameOf(line));
      if (at < 0) out.dropped.push(`${key}: ${line}`);
      else out.different.push(`${key}: ${line}  ->  ${redact(left.splice(at, 1)[0])}`);
    }
    out.added.push(...left.map(l => `${key}: ${redact(nameOf(l))}`));
  }
  out.extraBlocks = [...storedBlocks.keys()].filter(key => !sentBlocks.has(key)).map(redact);
  return out;
}

/** Prints the comparison. True when every line in scope is stored as sent, and there was one to compare. */
function storedAsSent(label, c) {
  console.log(`  ${label}: SAME ${c.same} of ${c.total}; DIFFERENT ${c.different.length}; DROPPED ${c.dropped.length}; ` +
    `ADDED ${c.added.length}; blocks missing ${c.missingBlocks.length}, extra ${c.extraBlocks.length}`);
  for (const d of c.different) console.log(`    DIFFERENT ${d}`);
  for (const d of c.dropped) console.log(`    DROPPED   ${d}`);
  for (const d of c.missingBlocks) console.log(`    BLOCK MISSING ${d}`);
  if (c.added.length) measured(`${label}: lines ADDED by the server (names only): ${c.added.join(', ')}`);
  if (c.extraBlocks.length) measured(`${label}: blocks ADDED by the server (names only): ${c.extraBlocks.join(', ')}`);
  return c.total > 0 && c.same === c.total;
}

const isZoneBlock = key => key.startsWith('VTIMEZONE');
const isTaskBlock = key => !isZoneBlock(key);

const status = async url => (await dav('PROPFIND', url, { body: PROPFIND(['d:resourcetype']), headers: { Depth: '0' } })).status;

let collectionUrl = null;
let homeUrl = null;
let entriesBefore;
let cleanupFailed = false;

/** Deletes the scratch collection, only at a URL that passes the minted-path test, and confirms it gone. */
async function cleanup() {
  if (!collectionUrl || !minted.isMintedUnder(collectionUrl, ROOT, homeUrl)) return;
  // The DELETE goes first and unconditionally: a read that failed before it would leave the collection.
  const del = await dav('DELETE', collectionUrl);
  const after = await status(collectionUrl);
  check('cleanup. the scratch collection is gone', after === 404, `DELETE ${del.status}, PROPFIND after ${after}`);
  if (after !== 404) {
    cleanupFailed = true;
    console.log(`  LEFT BEHIND: the calendar collection with path segment ${SEGMENT} in the calendar home, display name "${DISPLAY_NAME}"`);
  }
  // Caught here: by now the collection's fate is known, and the caller's catch reads a throw as unknown.
  try {
    const entriesAfter = await homeEntries(homeUrl);
    check('cleanup. the calendar home lists the same entries as before the run',
      entriesAfter.length === entriesBefore.length && entriesAfter.every((href, i) => href === entriesBefore[i]),
      `before ${entriesBefore.length}, after ${entriesAfter.length}`);
  } catch (err) {
    check('cleanup. the calendar home could be listed after the delete', false, redact(err?.message ?? String(err)));
  }
}

/** One step of the run: a throw fails that letter and the run goes on to the next. */
async function step(letter, name, fn) {
  try {
    await fn();
  } catch (err) {
    checkFor(letter, `${name} ran to completion`, false, redact(err?.message ?? String(err)));
  }
}

try {
  const cases = await buildCases();
  homeUrl = await discoverHome();
  entriesBefore = await homeEntries(homeUrl);
  const candidateUrl = new URL(`${SEGMENT}/`, homeUrl).href;
  if (!minted.isMintedUnder(candidateUrl, ROOT, homeUrl)) throw new Error('the scratch URL is not directly under the calendar home');
  console.log(`Scratch collection path segment: ${SEGMENT} (display name "${DISPLAY_NAME}")`);

  // --- d. the collection ----------------------------------------------------------------------------
  // From here the finally block cleans up, whatever the answer: a refusal may still have made it.
  collectionUrl = candidateUrl;
  const mk = await makeTaskList(candidateUrl);
  console.log(`  elements in the request tsdav built: ${mk.elements.join(', ')}`);
  checkFor('d', "MKCALENDAR as tsdav's makeCalendar sends it, tasks only and named, is accepted", ok2xx(mk), answer(mk));
  if (!ok2xx(mk)) throw new Error('stopping: no scratch collection to write into');

  await step('d', 'reading the collection back', async () => {
    const pf = await dav('PROPFIND', candidateUrl, {
      body: PROPFIND(['d:resourcetype', 'd:displayname', 'c:supported-calendar-component-set']), headers: { Depth: '0' },
    });
    const props = okProps(pf.text);
    const comps = compNames(el(props, 'supported-calendar-component-set') ?? '');
    const isCalendar = /<(?:[\w-]+:)?calendar[\s/>]/.test(el(props, 'resourcetype') ?? '');
    checkFor('d', 'the collection is a calendar and declares exactly VTODO', isCalendar && comps.length === 1 && comps[0] === 'VTODO',
      `PROPFIND ${pf.status}, calendar=${isCalendar}, components=[${comps.map(redact).join(',')}]`);
    const name = unescapeXml((el(props, 'displayname') ?? '').trim());
    measured(`d. the display name reads back equal to the one sent: ${name === DISPLAY_NAME}` +
      (name === DISPLAY_NAME ? '' : `; it reads back as "${redact(name)}"`));
  });

  const urlOf = label => new URL(`${SEGMENT}-${label}.ics`, candidateUrl).href;
  const put = (label, body, condition) =>
    dav('PUT', urlOf(label), { body, headers: { 'Content-Type': 'text/calendar; charset=utf-8', ...condition } });
  const etags = {};

  /** Writes a task, reads it back, and answers `letter` for its task blocks and `zoneLetter` for its definition. */
  async function store({ letter, zoneLetter, label, what, body, condition }) {
    const wrote = await put(label, body, condition);
    checkFor(letter, `PUT of ${what} (task ${label}) is accepted`, ok2xx(wrote), answer(wrote));
    if (!ok2xx(wrote)) {
      if (body.includes('BEGIN:VTIMEZONE')) {
        checkFor(zoneLetter, `the zone definition sent with task ${label} is stored as sent`, false, 'the PUT was refused');
        const bare = await put(label, body.replace(/BEGIN:VTIMEZONE[\s\S]*END:VTIMEZONE\r\n/, ''), condition);
        measured(`${letter}. the same task ${label} sent without its zone definition: ${answer(bare)}`);
      }
      return;
    }
    const got = await dav('GET', urlOf(label), { headers: { Accept: 'text/calendar' } });
    etags[label] = got.etag ?? wrote.etag;
    checkFor(letter, `${what} (task ${label}) is stored as sent`,
      storedAsSent(`task ${label}`, compare(body, got.text, isTaskBlock)) && got.status === 200, `GET ${got.status}`);
    const alarms = [...blocksOf(got.text).keys()].filter(key => key.includes('VALARM')).length;
    checkFor('alarm', `task ${label}${letter === 'done' ? ', in its done form,' : ''} is stored with no alarm`,
      got.status === 200 && alarms === 0, `${alarms} found`);
    if (label === 'undated') {
      // An ADDED line fails nothing above, and here an added date would be the whole answer.
      const dates = (blocksOf(got.text).get('VTODO') ?? []).map(nameOf).filter(name => name === 'DTSTART' || name === 'DUE');
      checkFor(letter, 'the server added no DTSTART and no DUE to it', got.status === 200 && dates.length === 0, `found [${dates.join(',')}]`);
    }
    if (body.includes('BEGIN:VTIMEZONE')) {
      checkFor(zoneLetter, `the zone definition sent with task ${label} is stored as sent`,
        storedAsSent(`task ${label}, zone definition`, compare(body, got.text, isZoneBlock)) && got.status === 200, `GET ${got.status}`);
    }
  }

  // --- a, b, c, e, f. one task per case ---------------------------------------------------------------
  for (const { letter, label, what, spec } of cases) {
    await step(letter, `task ${label}`, () =>
      store({ letter, zoneLetter: 'b', label, what, body: record(label, spec), condition: { 'If-None-Match': '*' } }));
  }

  // --- done. the one-off of (a), completed --------------------------------------------------------------
  await step('done', 'completing task once', async () => {
    if (!etags.once) throw new Error('task once was not stored, or gave no ETag');
    const { label, spec } = cases.find(c => c.label === 'once');
    await store({
      letter: 'done', zoneLetter: 'done', label, what: 'the one-off task in its done form, with If-Match,',
      body: record(label, spec, { done: true, sequence: 1 }), condition: { 'If-Match': etags.once },
    });
  });
} catch (err) {
  check('probe ran to completion', false, redact(err?.message ?? String(err)));
} finally {
  // --- cleanup ------------------------------------------------------------------------------------------
  try {
    await cleanup();
  } catch (err) {
    cleanupFailed = true;
    console.log(`Cleanup FAILED: ${redact(err?.message ?? String(err))}`);
    console.log(`  POSSIBLY LEFT BEHIND: the calendar collection with path segment ${SEGMENT} in the calendar home, display name "${DISPLAY_NAME}"`);
  }
}

console.log('');
for (const [letter, results] of answers) {
  const passed = results.filter(Boolean).length;
  let answered = passed === results.length ? 'YES' : 'NO';
  if (results.length === 0) answered = 'NOT MEASURED';
  console.log(`ANSWER ${letter}: ${answered} (${passed} of ${results.length} checks passed)`);
}
const verdict = failures() === 0 ? 'ALL CHECKS PASSED' : failures() + ' CHECK(S) FAILED';
console.log(`\n${verdict}${cleanupFailed ? ' — CLEANUP INCOMPLETE' : ''}`);
process.exit(failures() === 0 && !cleanupFailed ? 0 : 1);
