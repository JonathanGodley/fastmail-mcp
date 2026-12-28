// What does Fastmail mail for each request the calendar tools' `notify` switch sends (#114,
// #271, #282, #283)? Every write goes through the BUILT server (dist/index.js, via scripts/mcp-harness.mjs);
// a bounce from an address at .invalid is the evidence that a message went. Results are in
// scripts/probes/README.md.
//
// SENDS MAIL: every message a case triggers is really sent to .invalid and bounces back. The
// probe attributes each bounce by its Final-Recipient (an update's original lists every
// attendee), reads METHOD, SEQUENCE, PARTSTAT and the title's version tag from the attached
// original, and moves only its own run's bounces to Trash.
//
// A case whose bounce the create before it on the same event could be mistaken for (2, and 7 and
// 7q, which follow a create) runs in a second phase, after the first phase's bounces have
// arrived. Writes go to one temporary MKCALENDAR collection,
// made before the server's first CalDAV call (it caches its calendar list). A received invitation
// is a raw PUT with a foreign ORGANIZER. Cleanup deletes use the single headers already measured
// to send nothing (calendar-schedule-agent cases O5 and A2), and the collection is deleted only
// once it is empty.
//
// --cases 1,7,... runs a subset with the controls each needs. --timeout S and
// --grace S (default 360 and 90) apply to each phase. --repo PATH names another checkout whose
// dist/ and scripts/ to use; the default is the one this file is in. Output redacts every address,
// url and calendar path.
//
// Run, after npm run build:
//   python scripts/probes/run-probe.py calendar-notify-switch.probe.mjs [--cases 1,2]
import { fileURLToPath, pathToFileURL } from 'node:url';
import { existsSync, statSync, readdirSync } from 'node:fs';
import { join } from 'node:path';
// From beside this file, not from --repo: another checkout's copy may lack it.
import { makeRedact } from './probelib.mjs';

const argVal = n => { const i = process.argv.indexOf(n); return i > 1 ? process.argv[i + 1] : undefined; };
const REPO = argVal('--repo') ?? process.env.NOTIFY_PROBE_REPO ?? fileURLToPath(new URL('../../', import.meta.url));
const TIMEOUT_S = Number(argVal('--timeout') ?? process.env.NOTIFY_PROBE_TIMEOUT_S ?? 360);
const GRACE_S = Number(argVal('--grace') ?? process.env.NOTIFY_PROBE_GRACE_S ?? 90);
const POLL_S = 15;
if (!(TIMEOUT_S >= 0) || !(GRACE_S >= 0)) { console.error('--timeout and --grace take a number of seconds'); process.exit(1); }

const STAMP = Date.now();
const lp = label => `zzn-${label}-${STAMP}`;
const addr = label => `${lp(label)}@probe.invalid`;
const title = (group, v) => `zz notify probe ${group} v${v} ${STAMP}`;

// --- event groups: each is one event and the steps run on it ------------------------------
// kind: org (this account organises; made by create_calendar_event) or recv (raw PUT, foreign
// organiser). when: future or past. Steps: create | update | delete (tool) | the raw cleanup,
// which runs for any group whose last step is not a tool delete.
const GROUPS = [
  { id: 'EH', kind: 'org', when: 'future', guests: ['h'], steps: [
    { phase: 1, case: '1c', op: 'create', notify: true, guests: ['h'] },
    { phase: 1, case: '9', op: 'delete' }] },
  { id: 'E1', kind: 'org', when: 'future', guests: ['g'], steps: [
    { phase: 1, case: '1', op: 'create', guests: ['g'] },
    { phase: 2, case: '7', op: 'update', args: { participants: [] } }] },
  { id: 'E1Q', kind: 'org', when: 'future', guests: ['gq'], needs: ['E1'], steps: [
    { phase: 1, case: '1q', op: 'create', notify: false, guests: ['gq'] },
    { phase: 2, case: '7q', op: 'update', args: { participants: [], notify: false } }] },
  { id: 'E13', kind: 'org', when: 'future', guests: ['u'], steps: [
    { phase: 1, case: 'u0', op: 'create', guests: [] },
    { phase: 1, case: '13', op: 'update', args: { participants: ['u'] } }] },
  { id: 'E2', kind: 'org', when: 'future', guests: ['s'], steps: [
    { phase: 1, case: 's0', op: 'create', notify: false, guests: ['s'] },
    { phase: 2, case: '2', op: 'update', args: { notify: true } }] },
  { id: 'E3', kind: 'org', when: 'future', guests: ['k'], needs: ['EH'], steps: [
    { phase: 1, case: 'k0', op: 'create', notify: true, guests: ['k'] },
    { phase: 1, case: '3', op: 'update', args: { title: 2 } },
    { phase: 1, case: '4', op: 'update', args: { title: 3, notify: false } },
    { phase: 1, case: '8', op: 'delete', notify: false }] },
  { id: 'E5', kind: 'org', when: 'future', guests: ['a', 'b', 'c'], steps: [
    { phase: 1, case: 'ac0', op: 'create', notify: true, guests: ['a', 'c'] },
    { phase: 1, case: '5', op: 'update', args: { participants: ['a', 'b'] } }] },
  { id: 'E6', kind: 'org', when: 'future', guests: ['a6', 'b6', 'c6'], needs: ['E5'], steps: [
    { phase: 1, case: 'ac60', op: 'create', notify: true, guests: ['a6', 'c6'] },
    { phase: 1, case: '6', op: 'update', args: { participants: ['a6', 'b6'], notify: false } }] },
  { id: 'R10', kind: 'recv', when: 'future', organiser: 'o10', needs: ['R11'], steps: [
    { phase: 1, case: 'r10', op: 'rawRecv' },
    { phase: 1, case: '10', op: 'delete', notify: false }] },
  { id: 'R11', kind: 'recv', when: 'future', organiser: 'o11', steps: [
    { phase: 1, case: 'r11', op: 'rawRecv' },
    { phase: 1, case: '11', op: 'delete' }] },
  { id: 'E12', kind: 'org', when: 'past', guests: ['p'], needs: ['E12C'], steps: [
    { phase: 1, case: 'p0', op: 'create', notify: true, guests: ['p'] },
    { phase: 1, case: '12', op: 'delete' }] },
  { id: 'E12C', kind: 'org', when: 'past', guests: ['q'], steps: [
    { phase: 1, case: 'q0', op: 'create', notify: true, guests: ['q'] },
    { phase: 1, case: '12c', op: 'delete', notify: true }] },
];

// --- what each case expects, as filters over the attributed bounces -----------------------
// A bounce record: { who (guest label), phase, method, seq, ver, partstat }. `want` is the
// expected count; `maybe` the extra a measured-but-unpredicted outcome may add; `firm` marks a
// count the poll waits for (an outcome already measured by calendar-schedule-agent.probe.mjs).
const isCancel = b => b.method === 'CANCEL';
const CASES = [
  { label: '1c', group: 'EH', control: true, call: 'create_calendar_event notify: true, guest H',
    parts: [{ who: 'h', what: 'REQUEST', f: b => b.method === 'REQUEST', want: 1, firm: 1 }] },
  { label: '1', group: 'E1', call: 'create_calendar_event, notify omitted, guest G (the tool invites by default)',
    parts: [{ who: 'g', what: 'REQUEST, phase 1', f: b => b.phase === 1 && b.method === 'REQUEST', want: 1, firm: 1 }] },
  { label: '7', group: 'E1', call: 'update_calendar_event { participants: [] } on case 1\'s event, default notify (ORGANIZER kept; phase 2)',
    parts: [{ who: 'g', what: 'CANCEL, phase 2', f: b => b.phase === 2 && isCancel(b), want: 1, firm: 2 }] },
  { label: '1q', group: 'E1Q', call: 'create_calendar_event { notify: false }, guest GQ',
    parts: [{ who: 'gq', what: 'any, first seen in phase 1', f: b => b.phase === 1, want: 0 }], controls: ['1'] },
  { label: '7q', group: 'E1Q', call: 'update_calendar_event { participants: [], notify: false } on case 1q\'s event (phase 2)',
    parts: [{ who: 'gq', what: 'any, phase 2', f: b => b.phase === 2, want: 0 }], controls: ['7'] },
  { label: 'u0', group: 'E13', setup: true, call: 'create_calendar_event with no participants',
    parts: [] },
  { label: '13', group: 'E13', call: 'update_calendar_event { participants: [U] } on an event with none, default notify (gives it its first ORGANIZER)',
    parts: [{ who: 'u', what: 'REQUEST', f: b => b.method === 'REQUEST', want: 1, firm: 1 }] },
  { label: 's0', group: 'E2', setup: true, call: 'create_calendar_event { notify: false }, guest S',
    parts: [{ who: 's', what: 'any, first seen in phase 1', f: b => b.phase === 1, want: 0 }] },
  { label: '2', group: 'E2', call: 'update_calendar_event { notify: true } only, on the silent event s0 made (phase 2)',
    parts: [{ who: 's', what: 'REQUEST, phase 2', f: b => b.phase === 2 && b.method === 'REQUEST', want: 1, firm: 2 }] },
  { label: 'k0', group: 'E3', setup: true, call: 'create_calendar_event notify: true, guest K (title v1)',
    parts: [{ who: 'k', what: 'REQUEST v1', f: b => b.method === 'REQUEST' && b.ver === 1, want: 1, firm: 1 }] },
  { label: '3', group: 'E3', call: 'update_calendar_event { title } (v2), default notify; the tool bumps no SEQUENCE',
    parts: [{ who: 'k', what: 'anything carrying v2', f: b => b.ver === 2, want: 0, maybe: 1 }] },
  { label: '4', group: 'E3', call: 'update_calendar_event { title (v3), notify: false }',
    parts: [{ who: 'k', what: 'anything carrying v3', f: b => b.ver === 3, want: 0 }], controls: ['k0', '3'],
    note: 'the zero only shows suppression if case 3 shows a title update mails' },
  { label: '8', group: 'E3', call: 'delete_calendar_event { notify: false } (Scheduling-Enabled: F + Schedule-Reply: F)',
    parts: [{ who: 'k', what: 'CANCEL', f: isCancel, want: 0 }], controls: ['k0', '9'] },
  { label: '9', group: 'EH', call: 'delete_calendar_event, default notify, organised and invited',
    parts: [{ who: 'h', what: 'CANCEL', f: isCancel, want: 1, firm: 1 }] },
  { label: 'ac0', group: 'E5', setup: true, call: 'create_calendar_event notify: true, guests A and C',
    parts: [{ who: 'a', what: 'REQUEST seq 0', f: b => b.method === 'REQUEST' && b.seq === 0, want: 1, firm: 1 },
      { who: 'c', what: 'REQUEST seq 0', f: b => b.method === 'REQUEST' && b.seq === 0, want: 1, firm: 1 }] },
  { label: '5', group: 'E5', call: 'update_calendar_event { participants: [A, B] }, default notify (keep A, add B, remove C)',
    // Measured 0 on 2026-12-18: a participants-only change did not mail the kept guest.
    parts: [{ who: 'a', what: 'REQUEST seq >= 1 (update)', f: b => b.method === 'REQUEST' && b.seq >= 1, want: 0, maybe: 1 },
      { who: 'b', what: 'REQUEST (invitation)', f: b => b.method === 'REQUEST', want: 1 },
      { who: 'c', what: 'CANCEL', f: isCancel, want: 1 }] },
  { label: 'ac60', group: 'E6', setup: true, call: 'create_calendar_event notify: true, guests A6 and C6',
    parts: [{ who: 'a6', what: 'REQUEST seq 0', f: b => b.method === 'REQUEST' && b.seq === 0, want: 1, firm: 1 },
      { who: 'c6', what: 'REQUEST seq 0', f: b => b.method === 'REQUEST' && b.seq === 0, want: 1, firm: 1 }] },
  { label: '6', group: 'E6', call: 'update_calendar_event { participants: [A6, B6], notify: false }',
    parts: [{ who: 'a6', what: 'CANCEL or SEQUENCE >= 1', f: b => isCancel(b) || b.seq >= 1, want: 0 },
      { who: 'b6', what: 'any', f: () => true, want: 0 },
      { who: 'c6', what: 'CANCEL or SEQUENCE >= 1', f: b => isCancel(b) || b.seq >= 1, want: 0 }], controls: ['ac60', '5'] },
  { label: '10', group: 'R10', call: 'delete_calendar_event { notify: false } on a received copy (both headers)',
    parts: [{ who: 'o10', what: 'any', f: () => true, want: 0 }], controls: ['11'] },
  { label: '11', group: 'R11', call: 'delete_calendar_event, default notify, on a received copy',
    parts: [{ who: 'o11', what: 'REPLY PARTSTAT=DECLINED', f: b => b.method === 'REPLY' && /DECLINED/i.test(b.partstat ?? ''), want: 1, firm: 1 }] },
  { label: 'p0', group: 'E12', setup: true, call: 'create_calendar_event notify: true, guest P, ended about a day ago',
    parts: [{ who: 'p', what: 'REQUEST', f: b => b.method === 'REQUEST', want: 1 }] },
  { label: '12', group: 'E12', call: 'delete_calendar_event, default notify (the tool defaults off: ended)',
    parts: [{ who: 'p', what: 'CANCEL', f: isCancel, want: 0 }], controls: ['p0', '12c'] },
  { label: 'q0', group: 'E12C', setup: true, call: 'create_calendar_event notify: true, guest Q, ended about a day ago',
    parts: [{ who: 'q', what: 'REQUEST', f: b => b.method === 'REQUEST', want: 1 }] },
  { label: '12c', group: 'E12C', call: 'delete_calendar_event { notify: true } on the same setup',
    parts: [{ who: 'q', what: 'CANCEL', f: isCancel, want: 1 }] },
];

// --- selection -------------------------------------------------------------------------------
const pick = (argVal('--cases') ?? process.env.NOTIFY_PROBE_CASES ?? '').split(',').map(s => s.trim().toLowerCase()).filter(Boolean);
const named = CASES.filter(c => !c.setup);
const unknown = pick.filter(l => !named.some(c => c.label === l));
if (unknown.length) { console.error(`unknown case(s): ${unknown.join(', ')}; known: ${named.map(c => c.label).join(', ')}`); process.exit(1); }
const groupIds = new Set(pick.length ? pick.map(l => CASES.find(c => c.label === l).group) : GROUPS.filter(g => !g.optional).map(g => g.id));
for (let grew = true; grew;) {
  grew = false;
  for (const g of GROUPS) if (groupIds.has(g.id)) for (const n of g.needs ?? []) if (!groupIds.has(n)) { groupIds.add(n); grew = true; }
}
const RUN_GROUPS = GROUPS.filter(g => groupIds.has(g.id));
const RUN_CASES = CASES.filter(c => groupIds.has(c.group));
const WHO = [...new Set(RUN_GROUPS.flatMap(g => g.kind === 'org' ? g.guests : [g.organiser]))];
const wantTotal = RUN_CASES.flatMap(c => c.parts).reduce((n, p) => n + p.want, 0);
const maybeTotal = RUN_CASES.flatMap(c => c.parts).reduce((n, p) => n + (p.maybe ?? 0), 0);

console.log(`groups: ${RUN_GROUPS.map(g => g.id).join(', ')}`);
console.log('case table (case | tool call | expected bounces | controls):');
for (const c of RUN_CASES) {
  const exp = c.parts.map(p => `${p.who.toUpperCase()}: ${p.want}${p.maybe ? ` (or ${p.want + p.maybe})` : ''} x ${p.what}`).join('; ');
  console.log(`  ${c.label}${c.setup ? ' (setup)' : c.control ? ' (control)' : ''} | ${c.call} | ${exp} | ${(c.controls ?? []).join(', ') || '-'}${c.note ? ` | note: ${c.note}` : ''}`);
}
console.log(`expected total bounces: ${wantTotal}${maybeTotal ? ` (up to ${wantTotal + maybeTotal})` : ''}`);

// --- preconditions, all before any network call ---------------------------------------------
const USERNAME = process.env.FASTMAIL_CALDAV_USERNAME, PASSWORD = process.env.FASTMAIL_CALDAV_PASSWORD;
if (!process.env.FASTMAIL_API_TOKEN || !USERNAME || !PASSWORD) {
  console.error('FASTMAIL_API_TOKEN / FASTMAIL_CALDAV_USERNAME / FASTMAIL_CALDAV_PASSWORD not set; run through scripts/probes/run-probe.py. Nothing was sent.');
  process.exit(1);
}
const DIST = join(REPO, 'dist', 'index.js');
if (!existsSync(DIST)) { console.error('no dist/index.js in the checkout; run npm run build there first. Nothing was sent.'); process.exit(1); }
const newestSrc = (dir) => readdirSync(dir, { withFileTypes: true }).reduce((m, e) => {
  const p = join(dir, e.name);
  if (e.isDirectory()) return e.name === 'testing' ? m : Math.max(m, newestSrc(p));
  return /\.ts$/.test(e.name) && !/\.test\.ts$/.test(e.name) ? Math.max(m, statSync(p).mtimeMs) : m;
}, 0);
if (statSync(DIST).mtimeMs < newestSrc(join(REPO, 'src'))) {
  console.error('dist/index.js is older than src/; run npm run build in the checkout first. Nothing was sent.');
  process.exit(1);
}

const { createClient } = await import(pathToFileURL(join(REPO, 'scripts', 'mcp-harness.mjs')).href);
const { makeChecker } = await import(pathToFileURL(join(REPO, 'scripts', 'probes', 'probelib.mjs')).href);
const { getSession, jmap, downloadBlob } = await import(pathToFileURL(join(REPO, 'scripts', 'probes', 'jmaplib.mjs')).href);
const { check, failures } = makeChecker();

const ROOT = 'https://caldav.fastmail.com/dav/';
const AUTH = 'Basic ' + Buffer.from(`${USERNAME}:${PASSWORD}`).toString('base64');
async function dav(method, url, { body, headers = {} } = {}) {
  const r = await fetch(url, { method, headers: { Authorization: AUTH, ...(body !== undefined ? { 'Content-Type': 'text/xml;charset=UTF-8' } : {}), ...headers }, body });
  return { status: r.status, headers: r.headers, text: await r.text() };
}
const elRe = n => new RegExp(`<(?:[\\w-]+:)?${n}(?:\\s[^>]*)?>([\\s\\S]*?)<\\/(?:[\\w-]+:)?${n}>`);
const el = (x, n) => x?.match(elRe(n))?.[1];
const abs = h => new URL(h, ROOT).href;
const PF = props => `<?xml version="1.0" encoding="utf-8"?>\n<d:propfind xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav"><d:prop>${props.map(p => `<${p}/>`).join('')}</d:prop></d:propfind>`;
const unfold = ics => ics.replace(/\r\n[ \t]/g, '').split(/\r?\n/);
const redact = makeRedact(USERNAME);
const sleep = s => new Promise(r => setTimeout(r, s * 1000));
const ICS = 'text/calendar; charset=utf-8';
const ok2 = s => s >= 200 && s < 300;
const isProp = (l, n) => l.toUpperCase().startsWith(n + ':') || l.toUpperCase().startsWith(n + ';');
const icsStamp = ms => new Date(ms).toISOString().slice(0, 19).replace(/[-:]/g, '') + 'Z';
const isoZ = ms => new Date(ms).toISOString().slice(0, 19) + 'Z';

// Dates at run time: future groups a month out, one day apart; past groups ended about 25 hours
// ago, which is past for the tool's default and inside Cyrus's 7-day historical cutoff.
const HOUR = 3600_000, DAY = 24 * HOUR;
const base = Math.floor(Date.now() / HOUR) * HOUR;
function datesFor(g, i) {
  if (g.when === 'past') { const end = base - 25 * HOUR - i * HOUR; return { start: end - HOUR, end }; }
  const start = base + (30 + i) * DAY;
  return { start, end: start + HOUR };
}

// --- reads of the stored copy -----------------------------------------------------------------
function guestFacts(ics, label) {
  const l = unfold(ics).find(x => isProp(x, 'ATTENDEE') && x.toLowerCase().includes(`mailto:${addr(label).toLowerCase()}`));
  if (!l) return `${label.toUpperCase()} absent`;
  const params = l.slice(0, l.toLowerCase().indexOf('mailto:'));
  return `${label.toUpperCase()} agent ${params.match(/;SCHEDULE-AGENT=([^;:]+)/i)?.[1] ?? 'default'} status ${params.match(/;SCHEDULE-STATUS="?([\d.,]+)/i)?.[1] ?? 'none'}`;
}
async function readBack(ev, when) {
  const g = await dav('GET', ev.href);
  ev.etag = g.headers.get('etag');
  if (g.status !== 200) { console.log(`    read ${when}: HTTP ${g.status}`); return g.status; }
  const lines = unfold(g.text);
  const seq = lines.find(l => isProp(l, 'SEQUENCE'))?.split(':').pop() ?? 'none';
  const org = lines.find(l => isProp(l, 'ORGANIZER'));
  const orgStatus = org?.match(/;SCHEDULE-STATUS="?([\d.,]+)/i)?.[1];
  // An org event's attendee lines that are no run guest's: the organiser's own line (#282, #283).
  const guestAddrs = ev.g.kind === 'org' ? ev.g.guests.map(l => `mailto:${addr(l).toLowerCase()}`) : [];
  const own = lines.filter(l => isProp(l, 'ATTENDEE') && !guestAddrs.some(a => l.toLowerCase().includes(a)))
    .map(l => l.match(/;PARTSTAT=([^;:]+)/i)?.[1] ?? 'no PARTSTAT');
  const people = ev.g.kind === 'org'
    ? [...ev.g.guests.map(l => guestFacts(g.text, l)), `other attendee lines ${own.length ? own.join('/') : 'none'}`].join(', ')
    : `ORGANIZER status ${orgStatus ?? 'none'}`;
  console.log(`    read ${when}: HTTP 200, ORGANIZER ${org ? 'present' : 'absent'}, SEQUENCE ${seq}, ${people}`);
  return 200;
}

// --- tool calls: print tokens only --------------------------------------------------------------
const REASONS = [
  [/as you asked/, 'caller'], [/has a guest the server mails/, 'mailed-guests'], [/no guest on the event is one/, 'no-mailed-guests'],
  [/the event has ended/, 'ended'], [/invitation you received/, 'received'], [/organizer line tells/, 'organizer-silent'],
  [/^, by default(?: \(|$)/, 'create-default'],
];
const ERRORS = [[/^Calendar not found/i, 'calendar-not-found'], [/notify on its own/i, 'notify-alone-refused'],
  [/Calendar event not found/i, 'event-not-found'], [/CalDAV not configured/i, 'caldav-not-configured']];
function tokens(t) {
  const m = t.match(/Scheduling was (left on|suppressed)([^:]*)/);
  if (!m) return 'no scheduling sentence';
  const out = [m[1] === 'left on' ? 'left on' : 'suppressed', `reason ${REASONS.find(([re]) => re.test(m[2]))?.[1] ?? 'unrecognised'}`];
  const silent = t.match(/(\d+) guests? (?:was|were) written silent/); if (silent) out.push(`silentGuests ${silent[1]}`);
  const un = t.match(/(\d+) silent guests? had the silent mark removed/); if (un) out.push(`unsilenced ${un[1]}`);
  return out.join(', ');
}
let client;
async function tool(name, args) {
  try {
    const r = await client.call(name, args);
    const t = (r?.content ?? []).map(c => c.text ?? '').join('\n');
    if (r?.isError) return { ok: false, t, line: `error (${ERRORS.find(([re]) => re.test(t))?.[1] ?? 'other'}, ${t.length} chars)` };
    return { ok: true, t, line: `ok; scheduling: ${tokens(t)}` };
  } catch (e) {
    return { ok: false, t: '', line: `JSON-RPC rejected (${/InvalidParams|-32602/.test(String(e?.message)) ? 'invalid params' : 'other'})` };
  }
}

// --- running a group's steps --------------------------------------------------------------------
let cal = null, me = null;
const events = new Map(); // group id -> { g, uid, href, etag, ver, gone, phase2Pending }
function buildReceived(ev, d) {
  return ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//fastmail-mcp//notify-switch-probe//EN', 'BEGIN:VEVENT',
    `UID:${ev.uid}`, `DTSTAMP:${icsStamp(Date.now())}`, 'SEQUENCE:0', `DTSTART:${icsStamp(d.start)}`, `DTEND:${icsStamp(d.end)}`,
    `SUMMARY:${title(ev.g.id, 1)}`,
    `ORGANIZER;CN=Probe Organiser:mailto:${addr(ev.g.organiser)}`,
    `ATTENDEE;CN=Probe Organiser;PARTSTAT=ACCEPTED;ROLE=CHAIR:mailto:${addr(ev.g.organiser)}`,
    `ATTENDEE;PARTSTAT=NEEDS-ACTION;RSVP=TRUE;ROLE=REQ-PARTICIPANT:${me}`,
    'END:VEVENT', 'END:VCALENDAR'].join('\r\n') + '\r\n';
}
class Stop extends Error {}
async function runStep(ev, s) {
  const tag = `  [${s.case}] ${ev.g.id} ${s.op}`;
  if (s.op === 'rawRecv') {
    ev.uid = `zzn-${ev.g.id.toLowerCase()}-${STAMP}@probe.invalid`;
    ev.href = new URL(`${ev.uid}.ics`, cal).href;
    const p = await dav('PUT', ev.href, { body: buildReceived(ev, ev.dates), headers: { 'Content-Type': ICS, 'If-None-Match': '*' } });
    console.log(`${tag}: raw PUT HTTP ${p.status}`);
    check(`${ev.g.id} received copy created`, p.status === 201, `HTTP ${p.status}`);
    if (!ok2(p.status)) throw new Error(`${ev.g.id} not created`);
    await readBack(ev, 'after raw PUT');
    return;
  }
  if (s.op === 'create') {
    ev.ver = 1;
    const args = { calendarId: cal, title: title(ev.g.id, 1), start: isoZ(ev.dates.start), end: isoZ(ev.dates.end),
      participants: s.guests.map(l => ({ email: addr(l) })), ...(s.notify !== undefined ? { notify: s.notify } : {}) };
    const r = await tool('create_calendar_event', args);
    console.log(`${tag}${s.notify === undefined ? ' (notify omitted)' : ` (notify: ${s.notify})`}: ${r.line}`);
    const uid = /Event ID: ([^\s.]+)\.?/.exec(r.t)?.[1];
    check(`${ev.g.id} created through the tool`, r.ok && !!uid);
    if (!r.ok || !uid) throw new Error(`${ev.g.id} not created`);
    ev.uid = uid;
    ev.href = new URL(`${uid}.ics`, cal).href;
    const st = await readBack(ev, 'after create');
    check(`${ev.g.id} landed in the temporary collection`, st === 200, `HTTP ${st}`);
    if (st !== 200) throw new Stop(`${ev.g.id} was not found in the temporary collection after create`);
    return;
  }
  if (s.op === 'update') {
    const a = s.args;
    const args = { eventId: ev.uid,
      ...(a.title !== undefined ? { title: title(ev.g.id, a.title) } : {}),
      ...(a.participants !== undefined ? { participants: a.participants.map(l => ({ email: addr(l) })) } : {}),
      ...(a.notify !== undefined ? { notify: a.notify } : {}) };
    const r = await tool('update_calendar_event', args);
    console.log(`${tag} {${Object.keys(args).filter(k => k !== 'eventId').join(', ')}}${a.notify === undefined ? ' (notify omitted)' : ` (notify: ${a.notify})`}: ${r.line}`);
    check(`case ${s.case} update accepted`, r.ok);
    if (a.title !== undefined && r.ok) ev.ver = a.title;
    await readBack(ev, `after case ${s.case}`);
    return;
  }
  if (s.op === 'delete') {
    const r = await tool('delete_calendar_event', { eventId: ev.uid, ...(s.notify !== undefined ? { notify: s.notify } : {}) });
    console.log(`${tag}${s.notify === undefined ? ' (notify omitted)' : ` (notify: ${s.notify})`}: ${r.line}`);
    check(`case ${s.case} delete accepted`, r.ok);
    if (r.ok) ev.gone = true;
    const g = await dav('GET', ev.href);
    console.log(`    read after case ${s.case}: HTTP ${g.status}`);
  }
}
async function runGroup(ev, phase) {
  for (const s of ev.g.steps.filter(x => x.phase === phase)) {
    if (ev.failed) return;
    try { await runStep(ev, s); } catch (e) {
      if (e instanceof Stop) throw e;
      ev.failed = true;
      console.log(`  [${s.case}] ${ev.g.id}: ${redact(e?.message ?? e)}; the group's later steps are skipped`);
    }
  }
}
// Silent raw delete of anything still standing, with the single headers already measured.
async function rawCleanup(ev) {
  if (ev.gone || !ev.href) return;
  const g = await dav('GET', ev.href);
  if (g.status === 404) { ev.gone = true; return; }
  const etag = g.headers.get('etag');
  const hdr = ev.g.kind === 'recv' ? { 'Schedule-Reply': 'F' } : { 'Scheduling-Enabled': 'F' };
  const d = await dav('DELETE', ev.href, { headers: { ...(etag ? { 'If-Match': etag } : {}), ...hdr } });
  console.log(`  cleanup ${ev.g.id}: raw DELETE (${Object.keys(hdr)[0]}: F) HTTP ${d.status}`);
  if (ok2(d.status)) ev.gone = true;
}

// --- bounces ------------------------------------------------------------------------------------
let session = null;
const after = new Date(STAMP - 120_000).toISOString().replace(/\.\d{3}Z$/, 'Z');
const seen = new Map(); // email id -> { bounce, records: [...] }
const bounces = []; // { id, who, phase, method, seq, ver, partstat, note }
let phase = 1;
const walk = (part, f) => { if (!part) return; f(part); for (const s of part.subParts ?? []) walk(s, f); };
const runAddr = new Map(WHO.map(l => [addr(l).toLowerCase(), l]));

async function recipientsOf(email) {
  let dsn = null, rfc822 = null;
  walk(email.bodyStructure, p => {
    const t = (p.type ?? '').toLowerCase();
    if (t === 'message/delivery-status' && !dsn) dsn = p;
    if (t === 'message/rfc822' && !rfc822) rfc822 = p;
  });
  const found = new Set();
  if (dsn) {
    const s = (await downloadBlob(session, dsn.blobId, 'status.txt', 'text/plain')).toString('latin1');
    for (const m of s.matchAll(/^(?:Final|Original)-Recipient:\s*rfc822;\s*<?([^\s>]+)>?/gim)) found.add(m[1].toLowerCase());
  }
  if (!found.size && rfc822) {
    const r = await jmap(session, [['Email/parse', { accountId: session.accountId, blobIds: [rfc822.blobId], properties: ['to'] }, 'p']]);
    for (const a of r.methodResponses[0][1].parsed?.[rfc822.blobId]?.to ?? []) if (a.email) found.add(a.email.toLowerCase());
  }
  return [...found].map(a => runAddr.get(a)).filter(Boolean);
}
async function originalCalendar(email) {
  let calPart = null, rfc822 = null;
  walk(email.bodyStructure, p => {
    const t = (p.type ?? '').toLowerCase();
    if (t === 'text/calendar' && !calPart) calPart = p;
    if (t === 'message/rfc822' && !rfc822) rfc822 = p;
  });
  if (!calPart && rfc822) {
    const r = await jmap(session, [['Email/parse', { accountId: session.accountId, blobIds: [rfc822.blobId], properties: ['bodyStructure'] }, 'p']]);
    walk(r.methodResponses[0][1].parsed?.[rfc822.blobId]?.bodyStructure, p => { if (!calPart && (p.type ?? '').toLowerCase() === 'text/calendar') calPart = p; });
  }
  if (!calPart) return { note: rfc822 ? 'original has no text/calendar' : 'no original attached' };
  const ics = unfold((await downloadBlob(session, calPart.blobId, 'invite.ics', 'text/calendar')).toString('utf8'));
  const method = (ics.find(l => isProp(l, 'METHOD'))?.split(':').pop() ?? '?').toUpperCase();
  const seq = Number(ics.find(l => isProp(l, 'SEQUENCE'))?.split(':').pop() ?? 0);
  const summary = ics.find(l => isProp(l, 'SUMMARY')) ?? '';
  const ver = summary.includes(String(STAMP)) ? Number(summary.match(/ v(\d+) \d+\s*$/)?.[1] ?? NaN) : NaN;
  const partstat = ics.filter(l => isProp(l, 'ATTENDEE')).map(l => l.match(/;PARTSTAT=([^;:]+)/i)?.[1]).filter(Boolean).join('/');
  return { method, seq, ver, partstat };
}
async function poll() {
  const terms = [...WHO.map(lp), String(STAMP)];
  const q = await jmap(session, terms.map((t, i) => ['Email/query', { accountId: session.accountId, filter: { text: t, after }, limit: 100 }, `q${i}`]));
  const ids = [...new Set(q.methodResponses.filter(r => r[0] === 'Email/query').flatMap(r => r[1].ids ?? []))].filter(id => !seen.has(id));
  if (!ids.length) return;
  const got = await jmap(session, [['Email/get', { accountId: session.accountId, ids, properties: ['id', 'blobId', 'receivedAt', 'bodyStructure'] }, 'g']]);
  for (const e of got.methodResponses[0][1].list ?? []) {
    const types = []; walk(e.bodyStructure, p => types.push((p.type ?? '').toLowerCase()));
    const isBounce = types.includes('message/delivery-status') || types.includes('multipart/report');
    const who = isBounce ? await recipientsOf(e) : [];
    seen.set(e.id, { bounce: isBounce, attributed: who.length > 0 });
    if (!who.length) continue;
    let o;
    try { o = await originalCalendar(e); } catch (err) { o = { note: `original unread (${redact(err?.message ?? err)})` }; }
    for (const w of who) bounces.push({ id: e.id, who: w, phase, ...o });
  }
}
const count = (part) => bounces.filter(b => b.who === part.who && part.f(b)).length;
const firmIn = p => RUN_CASES.filter(c => c.parts.some(x => x.firm === p)).every(c => c.parts.filter(x => x.firm === p).every(x => count(x) >= x.want));
async function waitPhase(p) {
  const deadline = Date.now() + TIMEOUT_S * 1000;
  console.log(`phase ${p}: polling for bounces (timeout ${TIMEOUT_S}s, then ${GRACE_S}s grace)`);
  for (;;) {
    try { await poll(); } catch (e) { console.log(`poll error: ${redact(e?.message ?? e)}`); }
    if (firmIn(p) || Date.now() >= deadline) break;
    await sleep(POLL_S);
  }
  console.log(`phase ${p}: firm controls arrived before grace: ${firmIn(p) ? 'yes' : 'no'}; waiting ${GRACE_S}s`);
  await sleep(GRACE_S);
  try { await poll(); } catch (e) { console.log(`poll error: ${redact(e?.message ?? e)}`); }
}

// --- the run --------------------------------------------------------------------------------------
let made = false, stopped = null;
try {
  client = createClient({ env: process.env });
  await client.init();
  // A stale build would exercise the wrong code; tools/list reaches no account.
  const listed = (await client.list())?.tools ?? [];
  for (const n of ['create_calendar_event', 'update_calendar_event', 'delete_calendar_event']) {
    const has = !!listed.find(t => t.name === n)?.inputSchema?.properties?.notify;
    check(`built server's ${n} takes notify`, has);
    if (!has) throw new Stop('the built server has no notify switch');
  }
  const root = await dav('PROPFIND', ROOT, { body: PF(['d:current-user-principal']), headers: { Depth: '0' } });
  const principal = abs(el(el(root.text, 'current-user-principal'), 'href').trim());
  const pp = await dav('PROPFIND', principal, { body: PF(['c:calendar-home-set', 'c:calendar-user-address-set']), headers: { Depth: '0' } });
  const home = abs(el(el(pp.text, 'calendar-home-set'), 'href').trim());
  me = [...(el(pp.text, 'calendar-user-address-set') ?? '').matchAll(/<(?:[\w-]+:)?href>([^<]+)</g)].map(m => m[1].trim()).find(a => /^mailto:/i.test(a));
  if (!me) throw new Stop('the principal lists no mailto: calendar-user address');
  session = await getSession();

  // Before the server's first CalDAV call, which caches the calendar list.
  cal = new URL(`zz-notify-switch-probe-${STAMP}/`, home).href;
  const m = await dav('MKCALENDAR', cal, { body: `<c:mkcalendar xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav"><d:set><d:prop><d:displayname>zz notify-switch probe</d:displayname><c:supported-calendar-component-set><c:comp name="VEVENT"/></c:supported-calendar-component-set></d:prop></d:set></c:mkcalendar>` });
  check('MKCALENDAR accepted (never falls back to a real calendar)', m.status === 201, `HTTP ${m.status}`);
  if (m.status !== 201) throw new Stop('no temporary calendar');
  made = true;

  // Targeting preflight: an event with no participants can mail no one.
  const pre = await tool('create_calendar_event', { calendarId: cal, title: `zz notify probe preflight ${STAMP}`,
    start: isoZ(base + 29 * DAY), end: isoZ(base + 29 * DAY + HOUR) });
  const preUid = /Event ID: ([^\s.]+)\.?/.exec(pre.t)?.[1];
  const preGet = preUid ? await dav('GET', new URL(`${preUid}.ics`, cal).href) : { status: 0 };
  check('preflight: a tool create lands in the temporary collection', pre.ok && preGet.status === 200, `${pre.line.split(';')[0]}, GET HTTP ${preGet.status}`);
  if (preUid) {
    const d = await dav('DELETE', new URL(`${preUid}.ics`, cal).href);
    console.log(`preflight cleanup: raw DELETE HTTP ${d.status}`);
  }
  if (!(pre.ok && preGet.status === 200)) {
    if (preUid && preGet.status !== 200) {
      const r = await tool('delete_calendar_event', { eventId: preUid });
      console.log(`preflight event landed elsewhere; tool delete (no participants): ${r.line}`);
    }
    throw new Stop('the tool could not target the temporary collection');
  }

  RUN_GROUPS.forEach((g, i) => events.set(g.id, { g, dates: datesFor(g, i) }));
  console.log('\nphase 1 writes');
  for (const ev of events.values()) { console.log(` ${ev.g.id}`); await runGroup(ev, 1); }
  await waitPhase(1);
  const phase2 = [...events.values()].filter(ev => ev.g.steps.some(s => s.phase === 2));
  if (phase2.length) {
    phase = 2;
    console.log('\nphase 2 writes');
    for (const ev of phase2) { console.log(` ${ev.g.id}`); await runGroup(ev, 2); }
  }
} catch (e) {
  stopped = e instanceof Stop ? e.message : redact(e?.message ?? e);
  check('probe ran to completion', false, stopped);
} finally {
  if (made) {
    for (const ev of events.values()) { try { await rawCleanup(ev); } catch (e) { console.log(`  cleanup ${ev.g.id}: ${redact(e?.message ?? e)}`); } }
    const l = await dav('PROPFIND', cal, { body: PF(['d:getetag']), headers: { Depth: '1' } });
    const left = [...l.text.matchAll(/<(?:[\w-]+:)?href>([^<]+)</g)].map(x => abs(x[1].trim())).filter(h => h !== cal).length;
    const empty = l.status === 207 && left === 0;
    check('temporary calendar empty before its delete (so the delete sends nothing)', empty, `HTTP ${l.status}, ${left} resource(s) left`);
    if (empty) {
      const d = await dav('DELETE', cal);
      check('temporary calendar deleted', d.status === 204 || d.status === 200, `HTTP ${d.status}`);
    } else console.log(`temporary calendar LEFT IN PLACE: segment zz-notify-switch-probe-${STAMP}`);
  }
  client?.close();
}

if (made && session) {
  // With no phase-2 group and no stop, phase 1's wait already covered every write.
  if ((phase === 2 || stopped) && events.size) await waitPhase(phase);

  console.log('\nbounces by guest (phase first seen, METHOD, SEQUENCE, title version, PARTSTAT on a REPLY):');
  for (const w of WHO) {
    const list = bounces.filter(b => b.who === w);
    console.log(`  ${w.toUpperCase()}: ${list.length}${list.length ? ' - ' + list.map(b => b.note ?? `p${b.phase} ${b.method} seq ${b.seq} v${Number.isNaN(b.ver) ? '?' : b.ver}${b.method === 'REPLY' ? ` ${b.partstat || 'none'}` : ''}`).join('; ') : ''}`);
  }
  console.log('\nresults:');
  const byLabel = new Map(RUN_CASES.map(c => [c.label, c]));
  const arrived = l => { const c = byLabel.get(l); return !!c && c.parts.some(p => count(p) > 0); };
  for (const c of RUN_CASES) {
    for (const p of c.parts) {
      const n = count(p);
      const ctl = p.want === 0 && c.controls ? ` (controls ${c.controls.map(l => `${l} ${arrived(l) ? 'arrived' : 'NOT arrived'}`).join(', ')})` : '';
      console.log(`  RESULT case ${c.label} ${p.who.toUpperCase()} ${p.what}: ${n} (expected ${p.want}${p.maybe ? ` or ${p.want + p.maybe}` : ''})${ctl}`);
    }
  }
  const total = bounces.length;
  console.log(`\nattributed bounces: ${total} (expected ${wantTotal}${maybeTotal ? ` to ${wantTotal + maybeTotal}` : ''})`);
  console.log(`matched messages not attributed to a run address (left untouched): ${[...seen.values()].filter(s => !s.attributed).length}`);

  const mine = [...new Set(bounces.map(b => b.id))];
  if (mine.length) {
    const mb = await jmap(session, [['Mailbox/get', { accountId: session.accountId, properties: ['id', 'role'] }, 'm']]);
    const trash = mb.methodResponses[0][1].list.find(x => x.role === 'trash')?.id;
    if (!trash) console.log('no mailbox with role trash; bounces left in place');
    else {
      const upd = Object.fromEntries(mine.map(id => [id, { mailboxIds: { [trash]: true } }]));
      const r = await jmap(session, [['Email/set', { accountId: session.accountId, update: upd }, 's']]);
      const res = r.methodResponses[0][1];
      const moved = Object.keys(res.updated ?? {}).length;
      check('every attributed bounce moved to Trash', moved === mine.length, `${moved} of ${mine.length} moved${res.notUpdated ? `, ${Object.keys(res.notUpdated).length} refused` : ''}`);
    }
  } else console.log('no bounces attributed; nothing moved');
}
process.exit(failures() ? 1 : 0);
