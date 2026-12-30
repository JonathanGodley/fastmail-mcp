// What this probe settles
// -----------------------
// #197: whether a task list a client makes on Fastmail's CalDAV server can hold a repeating task
// with a reminder. calendar-vtodo-write.probe.mjs showed a one-off VTODO stored, completed and
// queried; it left repeating tasks and alarms unmeasured. In one VTODO-only scratch collection:
//
//   1. a VTODO with DTSTART, DUE, RRULE:FREQ=WEEKLY and a VALARM is stored and read back as sent
//      (per block: each sent line SAME, DIFFERENT or DROPPED, each other stored line ADDED);
//   2. one occurrence is completed two ways, each on a task of its own:
//      (a) DTSTART and DUE moved to the next occurrence on the series block;
//      (b) a second VTODO block with RECURRENCE-ID carrying STATUS:COMPLETED;
//      and a third task is completed whole: (c) STATUS:COMPLETED on the series block, RRULE kept;
//   3. which tasks a calendar-query time-range matches: a window on the first occurrence, one on
//      the third alone, one wholly between the second and third, one before the first and one a
//      year on, beside a one-off task as the control; and what <C:expand> returns;
//   4. the same queries after the completions, and whether an untouched task still reads the same;
//   5. the collection deletes, and the calendar home lists the same entries as before.
//
// SAFETY. Raw CalDAV over bare `fetch`: no tsdav, not the built server. Everything is written into one
// collection minted by MKCALENDAR under a `probe-vtodo-repeat-` path segment directly in the calendar
// home; if MKCALENDAR is refused the probe stops, and never writes into an existing calendar. The
// `finally` deletes the collection (only a URL that passes the minted-path test) and confirms it
// gone. No task has an ATTENDEE or ORGANIZER, so nothing is mailed; every reminder is a pop-up
// (ACTION:DISPLAY) on a task dated 2036. Redirects are not followed and credentials go only to the
// CalDAV origin.
//
// OUTPUT is statuses, booleans, counts, component and property names, the probe's own task labels
// and its own invented lines. No href, ETag or login is printed; server text goes through redact.
// A `MEASURED` line is a fact about Fastmail and never fails the run.
//
// RESULT, 2026-12-30: this probe's row in README.md, and "The platform: what a task collection declares" in
// docs/fastmail-action-availability.md.
//
// Run: python scripts/probes/run-probe.py calendar-vtodo-repeat.probe.mjs

import { makeChecker, makeRedact, mintedPath } from './probelib.mjs';

const USERNAME = process.env.FASTMAIL_CALDAV_USERNAME;
const PASSWORD = process.env.FASTMAIL_CALDAV_PASSWORD;

if (!USERNAME || !PASSWORD) {
  console.error('FAIL  FASTMAIL_CALDAV_USERNAME / FASTMAIL_CALDAV_PASSWORD not set.');
  console.error('      Run through: python scripts/probes/run-probe.py calendar-vtodo-repeat.probe.mjs');
  process.exit(1);
}

const ROOT = 'https://caldav.fastmail.com/dav/';
const ORIGIN = new URL(ROOT).origin;
const AUTH = 'Basic ' + Buffer.from(`${USERNAME}:${PASSWORD}`).toString('base64');
const redact = makeRedact(USERNAME);

const PREFIX = 'probe-vtodo-repeat-';
const minted = mintedPath(PREFIX);
// The path segment is the probe's own constant, so it is what is printed if a manual delete is needed.
const SEGMENT = minted.mintedSegment();
const DISPLAY_NAME = 'MCP probe repeating VTODO scratch (temporary, safe to delete)';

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
const byText = (a, b) => a.localeCompare(b);

const NS = 'xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav"';
const PROPFIND = props => {
  const tags = props.map(p => '<' + p + '/>').join('');
  return `<?xml version="1.0" encoding="utf-8"?>\n<d:propfind ${NS}><d:prop>${tags}</d:prop></d:propfind>`;
};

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
  return elAll(pf.text, 'response').map(r => (el(r, 'href') ?? '').trim()).sort(byText);
}

// --- the invented tasks ---------------------------------------------------------------------------
// Weekly from Tuesday 5 February 2036, 09:00 to 09:30 in Sydney, which is UTC+11 until April: each
// occurrence starts at 22:00 UTC the day before.
const ZONE = 'Australia/Sydney';
const OCC = ['20360205', '20360212', '20360219'];
const WINDOWS = [
  ['before the first occurrence', '20360101T000000Z', '20360201T000000Z'],
  ['on the first occurrence', '20360204T000000Z', '20360205T000000Z'],
  ['between the second and third', '20360213T000000Z', '20360217T000000Z'],
  ['on the third occurrence alone', '20360218T000000Z', '20360219T000000Z'],
  ['on the occurrence 52 weeks on', '20370202T000000Z', '20370203T000000Z'],
];
const EXPAND = ['20360201T000000Z', '20360301T000000Z'];

const fmtUtc = d => d.toISOString().slice(0, 19).replace(/[-:]/g, '') + 'Z';
const DTSTAMP = fmtUtc(new Date());
const ALARM = ['BEGIN:VALARM', 'ACTION:DISPLAY', 'DESCRIPTION:MCP probe invented reminder', 'TRIGGER:-PT15M', 'END:VALARM'];
const times = occ => [`DTSTART;TZID=${ZONE}:${OCC[occ]}T090000`, `DUE;TZID=${ZONE}:${OCC[occ]}T093000`];
const completedLines = () => ['STATUS:COMPLETED', `COMPLETED:${fmtUtc(new Date())}`, 'PERCENT-COMPLETE:100'];

/** The series block of task `label`, or a one-off task when `repeat` is false. */
function series(label, { occ = 0, repeat = true, alarm = true, done = false, sequence } = {}) {
  return [
    'BEGIN:VTODO',
    `UID:${SEGMENT}-${label}@probe.invalid`,
    `DTSTAMP:${DTSTAMP}`,
    `SUMMARY:MCP probe invented task ${label}`,
    ...times(occ),
    ...(repeat ? ['RRULE:FREQ=WEEKLY'] : []),
    ...(done ? completedLines() : ['STATUS:NEEDS-ACTION']),
    ...(sequence === undefined ? [] : [`SEQUENCE:${sequence}`]),
    ...(alarm ? ALARM : []),
    'END:VTODO',
  ];
}

/** A completed block for one occurrence of task `label`. */
function completedOccurrence(label, occ) {
  return [
    'BEGIN:VTODO',
    `UID:${SEGMENT}-${label}@probe.invalid`,
    `DTSTAMP:${DTSTAMP}`,
    `RECURRENCE-ID;TZID=${ZONE}:${OCC[occ]}T090000`,
    `SUMMARY:MCP probe invented task ${label}`,
    ...times(occ),
    ...completedLines(),
    ...ALARM,
    'END:VTODO',
  ];
}

const calendar = (...blocks) =>
  ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//fastmail-mcp//probe vtodo repeat//EN', ...blocks.flat(), 'END:VCALENDAR', ''].join('\r\n');

// --- reading a record block by block ----------------------------------------------------------------
const linesOf = ics => ics.replace(/\r?\n[ \t]/g, '').split(/\r?\n/).filter(Boolean);
const nameOf = line => line.match(/^[^;:]+/)?.[0] ?? line;
const valueOf = line => line.slice(line.indexOf(':') + 1);

/** Each block's own lines, keyed by where it sits: `VTODO[series]`, `VTODO[<RECURRENCE-ID>]`, and a
 *  nested block under its parent's key. Two blocks with one key get a count after it. */
function blocksOf(ics) {
  const out = new Map();
  const keyFor = base => {
    let key = base;
    let n = 1;
    while (out.has(key)) {
      n++;
      key = `${base}#${n}`;
    }
    return key;
  };
  const walk = (b, parentKey) => {
    const rid = b.lines.find(l => nameOf(l) === 'RECURRENCE-ID');
    const todoKey = `VTODO[${rid ? valueOf(rid) : 'series'}]`;
    const own = b.name === 'VTODO' ? todoKey : b.name;
    const key = keyFor(parentKey ? `${parentKey}/${own}` : own);
    out.set(key, b.lines);
    for (const child of b.children) walk(child, b.name === 'VCALENDAR' ? '' : key);
  };
  const stack = [];
  for (const line of linesOf(ics)) {
    if (line.startsWith('BEGIN:')) {
      stack.push({ name: line.slice(6), lines: [], children: [] });
    } else if (!line.startsWith('END:')) {
      stack.at(-1)?.lines.push(line);
    } else {
      const block = stack.pop();
      if (stack.length) stack.at(-1).children.push(block);
      else walk(block, '');
    }
  }
  return out;
}

/** Sent against stored, block by block, each line counted once. */
function compare(sent, stored) {
  const sentBlocks = blocksOf(sent);
  const storedBlocks = blocksOf(stored);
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
  out.extraBlocks = [...storedBlocks.keys()].filter(k => !sentBlocks.has(k)).map(redact);
  return out;
}
const asSent = c => c.same === c.total && !c.added.length && !c.missingBlocks.length && !c.extraBlocks.length;

function report(label, c) {
  console.log(`  ${label}: SAME ${c.same} of ${c.total}; DIFFERENT ${c.different.length}; DROPPED ${c.dropped.length}; ` +
    `ADDED ${c.added.length}; blocks missing ${c.missingBlocks.length}, extra ${c.extraBlocks.length}`);
  for (const d of c.different) console.log(`    DIFFERENT ${d}`);
  for (const d of c.dropped) console.log(`    DROPPED   ${d}`);
  for (const d of c.added) console.log(`    ADDED (name only) ${d}`);
  for (const d of c.missingBlocks) console.log(`    BLOCK MISSING ${d}`);
  for (const d of c.extraBlocks) console.log(`    BLOCK EXTRA   ${d}`);
}

/** Counted from the record itself, not from the comparison: a second reading of what is stored. */
function shape(ics) {
  const blocks = [...blocksOf(ics)];
  const todos = blocks.filter(([k]) => /^VTODO\[[^\]]*\](#\d+)?$/.test(k));
  const parts = todos.map(([key, lines]) => {
    const alarms = blocks.filter(([k]) => k.startsWith(`${key}/VALARM`)).length;
    const one = n => lines.filter(l => nameOf(l) === n).map(l => redact(l)).join(' | ') || `no ${n}`;
    const rid = lines.find(l => nameOf(l) === 'RECURRENCE-ID');
    return `{${rid ? redact(rid) : 'no RECURRENCE-ID'}; ${one('DTSTART')}; ${one('DUE')}; ${one('RRULE')}; ${one('STATUS')}; alarms ${alarms}}`;
  });
  return `${todos.length} VTODO block(s): ${parts.join(' ')}`;
}

// --- queries ----------------------------------------------------------------------------------------
const LABEL = new RegExp(String.raw`^${SEGMENT}-(\w+)\.ics$`);
const labelOf = href => LABEL.exec(decodeURIComponent(href.trim().split('/').findLast(Boolean) ?? ''))?.[1] ?? '<other>';

/** A calendar-query with `inner` inside the VTODO comp-filter: which of the probe's tasks it names, and
 *  with `expand`, the record each comes back as. */
async function query(url, inner, expand) {
  const data = expand ? `<c:calendar-data><c:expand start="${expand[0]}" end="${expand[1]}"/></c:calendar-data>` : '';
  const body = `<?xml version="1.0" encoding="utf-8"?>\n<c:calendar-query ${NS}><d:prop><d:getetag/>${data}</d:prop><c:filter>` +
    `<c:comp-filter name="VCALENDAR"><c:comp-filter name="VTODO">${inner}</c:comp-filter></c:comp-filter>` +
    `</c:filter></c:calendar-query>`;
  const r = await dav('REPORT', url, { body, headers: { Depth: '1' } });
  // Thrown, not returned as no matches: a refused query would pass every "matches nothing" check.
  if (r.status !== 207) throw new Error(`calendar-query: HTTP ${r.status}`);
  const records = new Map();
  for (const response of elAll(r.text, 'response')) {
    records.set(labelOf(el(response, 'href') ?? ''), unescapeXml(el(response, 'calendar-data') ?? ''));
  }
  return { status: r.status, labels: [...records.keys()].sort(byText), records };
}
const timeRange = ([, start, end]) => `<c:time-range start="${start}" end="${end}"/>`;
const OPEN = '<c:prop-filter name="COMPLETED"><c:is-not-defined/></c:prop-filter>';

/** Every window, the open-tasks filter and the expansion, as `MEASURED` lines under `step`. */
async function runQueries(url, step) {
  const found = {};
  for (const window of WINDOWS) {
    const q = await query(url, timeRange(window));
    found[window[0]] = q.labels;
    measured(`${step}. time-range ${window[0]} (${window[1]} to ${window[2]}): HTTP ${q.status}, matched [${q.labels.join(',')}]`);
  }
  const open = await query(url, OPEN);
  measured(`${step}. filter "COMPLETED is not defined": HTTP ${open.status}, matched [${open.labels.join(',')}]`);
  const expanded = await query(url, `<c:time-range start="${EXPAND[0]}" end="${EXPAND[1]}"/>`, EXPAND);
  measured(`${step}. expand over ${EXPAND[0]} to ${EXPAND[1]}: HTTP ${expanded.status}, returned [${expanded.labels.join(',')}]`);
  for (const label of expanded.labels) console.log(`    ${label}: ${shape(expanded.records.get(label))}`);
  return found;
}

const mkcalendarBody =
  `<?xml version="1.0" encoding="utf-8"?>\n<c:mkcalendar ${NS}><d:set><d:prop>` +
  `<d:displayname>${escapeXml(DISPLAY_NAME)}</d:displayname>` +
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
  check('5. the scratch collection is gone', after === 404, `DELETE ${del.status}, PROPFIND after ${after}`);
  if (after !== 404) {
    cleanupFailed = true;
    console.log(`  LEFT BEHIND: the calendar collection with path segment ${SEGMENT} in the calendar home, display name "${DISPLAY_NAME}"`);
  }
  // Caught here: by now the collection's fate is known, and the caller's catch reads a throw as unknown.
  try {
    const entriesAfter = await homeEntries(homeUrl);
    check('5. the calendar home lists the same entries as before the run',
      entriesAfter.length === entriesBefore.length && entriesAfter.every((href, i) => href === entriesBefore[i]),
      `before ${entriesBefore.length}, after ${entriesAfter.length}`);
  } catch (err) {
    check('5. the calendar home could be listed after the delete', false, redact(err?.message ?? String(err)));
  }
}

/** One step of the run: a throw fails that step and the run goes on to the next. */
async function step(name, fn) {
  try {
    await fn();
  } catch (err) {
    check(`${name} ran to completion`, false, redact(err?.message ?? String(err)));
  }
}

try {
  homeUrl = await discoverHome();
  entriesBefore = await homeEntries(homeUrl);
  const candidateUrl = new URL(`${SEGMENT}/`, homeUrl).href;
  if (!minted.isMintedUnder(candidateUrl, ROOT, homeUrl)) throw new Error('the scratch URL is not directly under the calendar home');
  console.log(`Scratch collection path segment: ${SEGMENT} (display name "${DISPLAY_NAME}")`);

  // From here the finally block cleans up, whatever the answer: a refusal may still have made it.
  collectionUrl = candidateUrl;
  const mk = await dav('MKCALENDAR', candidateUrl, { body: mkcalendarBody });
  check('0. MKCALENDAR with a VTODO-only component set is accepted', ok2xx(mk), answer(mk));
  if (!ok2xx(mk)) throw new Error('stopping: no scratch collection to write into');

  const urlOf = label => new URL(`${SEGMENT}-${label}.ics`, candidateUrl).href;
  const ICS = { 'Content-Type': 'text/calendar; charset=utf-8' };
  const create = (label, body) => dav('PUT', urlOf(label), { body, headers: { ...ICS, 'If-None-Match': '*' } });
  const read = label => dav('GET', urlOf(label), { headers: { Accept: 'text/calendar' } });
  const etags = {};
  const stored = {};

  /** PUTs a new task, reads it back, and reports stored against sent. */
  async function store(label, body, what) {
    const put = await create(label, body);
    check(`1. PUT of ${what} (task ${label}) is accepted`, ok2xx(put), answer(put));
    if (!ok2xx(put)) return false;
    const got = await read(label);
    const c = compare(body, got.text);
    report(`1. task ${label}, stored against sent`, c);
    console.log(`    as stored: ${shape(got.text)}`);
    check(`1. task ${label} is read back as sent, block for block, with nothing added`, got.status === 200 && asSent(c), `GET ${got.status}`);
    etags[label] = put.etag ?? got.etag;
    stored[label] = got.text;
    return true;
  }

  /** Replaces a stored task under If-Match, reads it back, and reports stored against sent. */
  async function replace(label, body, what) {
    if (!etags[label]) throw new Error(`task ${label} was not stored, or gave no ETag`);
    const upd = await dav('PUT', urlOf(label), { body, headers: { ...ICS, 'If-Match': etags[label] } });
    check(`2. PUT of ${what} (task ${label}) with If-Match is accepted`, ok2xx(upd), answer(upd));
    if (!ok2xx(upd)) return;
    const got = await read(label);
    const c = compare(body, got.text);
    report(`2. task ${label}, stored against sent`, c);
    console.log(`    as stored: ${shape(got.text)}`);
    check(`2. task ${label} is read back as sent, block for block, with nothing added`, got.status === 200 && asSent(c), `GET ${got.status}`);
  }

  // --- 1. store the tasks -----------------------------------------------------------------------------
  // r stays untouched to the end; n is the one-off control; a and b have one occurrence completed, c the whole series.
  await step('1. the repeating task', async () => {
    const ok = await store('r', calendar(series('r')), 'a weekly VTODO with DTSTART, DUE and a VALARM');
    if (ok) return;
    // Refused whole: which part is it?
    const rule = await create('r1', calendar(series('r1', { alarm: false })));
    measured(`1. the same task with the RRULE and no VALARM: ${answer(rule)}`);
    const alarm = await create('r2', calendar(series('r2', { repeat: false })));
    measured(`1. the same task with the VALARM and no RRULE: ${answer(alarm)}`);
  });
  await step('1. the one-off control', () => store('n', calendar(series('n', { repeat: false })), 'a one-off VTODO with a VALARM'));
  for (const label of ['a', 'b', 'c']) {
    await step(`1. task ${label}`, () => store(label, calendar(series(label)), 'a weekly VTODO with DTSTART, DUE and a VALARM'));
  }

  // --- 3. what a time-range matches, before any completion ---------------------------------------------
  await step('3. the queries', async () => {
    const found = await runQueries(candidateUrl, '3');
    // The two controls that say the filter is read at all.
    check('3. the window on the first occurrence matches the one-off control', found['on the first occurrence'].includes('n'));
    check('3. the window before the first occurrence matches nothing', found['before the first occurrence'].length === 0);
    check('3. the window on the third occurrence does not match the one-off control', !found['on the third occurrence alone'].includes('n'));
  });

  // --- 2. complete one occurrence two ways, and a whole series ------------------------------------------
  await step('2a. the series moved on', () =>
    replace('a', calendar(series('a', { occ: 1, sequence: 1 })), 'the series with DTSTART and DUE moved to the second occurrence'));
  await step('2b. a completed occurrence', () =>
    replace('b', calendar(series('b', { sequence: 1 }), completedOccurrence('b', 0)),
      'the series plus a RECURRENCE-ID block for the first occurrence carrying STATUS:COMPLETED'));
  await step('2c. the series completed', () =>
    replace('c', calendar(series('c', { done: true, sequence: 1 })), 'the series block itself with STATUS:COMPLETED, RRULE kept'));

  // --- 4. the same reads after the completions ---------------------------------------------------------
  await step('4. the queries after the completions', () => runQueries(candidateUrl, '4'));
  await step('4. the untouched task', async () => {
    if (stored.r === undefined) throw new Error('task r was never stored');
    const again = await read('r');
    check('4. the untouched repeating task reads byte for byte as it did when stored', again.status === 200 && again.text === stored.r, `GET ${again.status}`);
    measured(`4. its ETag is the one its PUT or first GET gave: ${again.etag !== undefined && again.etag === etags.r}`);
  });
} catch (err) {
  check('probe ran to completion', false, redact(err?.message ?? String(err)));
} finally {
  // --- 5. delete the scratch collection, and confirm --------------------------------------------------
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
