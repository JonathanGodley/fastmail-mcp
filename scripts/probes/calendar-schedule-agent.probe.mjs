// What makes Fastmail's CalDAV scheduling layer (Cyrus, RFC 6638 implicit scheduling) send
// mail, and can a client stop it or read afterwards that it happened (#114, #271)? Unknowns:
//  1. Does SCHEDULE-AGENT=NONE on an ATTENDEE (RFC 6638 7.1) stop the invitation on create,
//     the update on a later PUT, and the cancellation on delete? Is the parameter kept on read?
//  2. After an invitation goes out, is SCHEDULE-STATUS written on the ATTENDEE line, so "were
//     the guests notified" can be read off the stored event, and does it survive a later PUT
//     that changes only the summary?
//  3. Flipping the agent on a PUT: NONE -> default (an invitation?), default -> NONE (a cancel?).
//  4. On a RECEIVED invitation, does a single-resource DELETE (the path delete_calendar_event
//     takes: an HTTP DELETE on the event's href with If-Match) send the organiser a decline,
//     and does the Schedule-Reply: F request header (RFC 6638 8.1) stop it? And does the
//     non-standard Cyrus header Scheduling-Enabled: F stop an organiser's cancellation?
//  5. (cases O6-O8, A3) Does Scheduling-Enabled: F on a PUT stop the update mail, and on the
//     create PUT the invitation? Does the cancellation after a default -> NONE flip come from the
//     PUT or the delete? Does a local summary edit of a received invitation send the organiser
//     anything?
//  6. (cases P1, P2) For an event that has already ended, does deleting it send the guest a
//     cancellation (organised) or the organiser a decline (received)?
//
// --cases O1,A1,... (env SCHEDULE_PROBE_CASES) runs only the named cases; the controls O1 and A1
// are added whenever an organised or received case is selected. Default: every case.
//
// Fixture: one temporary MKCALENDAR collection (no fallback to a real calendar), deleted in
// finally. Every other party is at the reserved .invalid TLD with a local part carrying the
// case label and a per-run stamp, so a bounce is attributed to its case by recipient address.
// Updates are round trips of the stored copy (GET, edit, PUT with If-Match), as
// update_calendar_event does. Each case DELETEs its own event; the collection delete should
// find it empty (deleting a collection that still holds events sends mail for them, #271).
//
// SENDS MAIL: every invitation, update, cancellation and decline the cases trigger is really
// sent. The .invalid recipients cannot receive it, so each comes back to the account as an
// "Undelivered Mail Returned to Sender" bounce; that bounce is the only evidence of a send.
// After the cases the probe polls JMAP for bounces naming each case's address, reads METHOD and
// PARTSTAT from the attached original, then moves exactly those bounces to Trash.
//
// Polling ends when the control cases (O1: 3 bounces, A1: 1) have arrived or after --timeout
// seconds (env SCHEDULE_PROBE_TIMEOUT_S, default 360), then waits --grace seconds more (env
// SCHEDULE_PROBE_GRACE_S, default 90) before a zero is read as a negative.
//
// Output never prints an address, subject, sender or body: statuses, counts, booleans, METHOD
// and PARTSTAT tokens and SCHEDULE-STATUS codes only.
// Run: python scripts/probes/run-probe.py calendar-schedule-agent.probe.mjs [--cases O6,A3] [--timeout S] [--grace S]
import { makeChecker } from './probelib.mjs';
import { getSession, jmap, downloadBlob } from './jmaplib.mjs';

const USERNAME = process.env.FASTMAIL_CALDAV_USERNAME, PASSWORD = process.env.FASTMAIL_CALDAV_PASSWORD;
if (!USERNAME || !PASSWORD) { console.error('FASTMAIL_CALDAV_USERNAME / FASTMAIL_CALDAV_PASSWORD not set; run through run-probe.py'); process.exit(1); }
const argVal = n => { const i = process.argv.indexOf(n); return i > 1 ? process.argv[i + 1] : undefined; };
const TIMEOUT_S = Number(argVal('--timeout') ?? process.env.SCHEDULE_PROBE_TIMEOUT_S ?? 360);
const GRACE_S = Number(argVal('--grace') ?? process.env.SCHEDULE_PROBE_GRACE_S ?? 90);
const POLL_S = 15;
if (!(TIMEOUT_S >= 0) || !(GRACE_S >= 0)) { console.error('--timeout and --grace take a number of seconds'); process.exit(1); }

const { check, failures } = makeChecker();
const ROOT = 'https://caldav.fastmail.com/dav/';
const AUTH = 'Basic ' + Buffer.from(`${USERNAME}:${PASSWORD}`).toString('base64');
async function dav(method, url, { body, headers = {} } = {}) {
  const r = await fetch(url, { method, headers: { Authorization: AUTH, ...(body !== undefined ? { 'Content-Type': 'text/xml;charset=UTF-8' } : {}), ...headers }, body });
  return { status: r.status, headers: r.headers, text: await r.text() };
}
const elRe = n => new RegExp(`<(?:[\\w-]+:)?${n}(?:\\s[^>]*)?>([\\s\\S]*?)<\\/(?:[\\w-]+:)?${n}>`);
const el = (x, n) => x.match(elRe(n))?.[1];
const abs = h => new URL(h, ROOT).href;
const PF = props => `<?xml version="1.0" encoding="utf-8"?>\n<d:propfind xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav"><d:prop>${props.map(p => `<${p}/>`).join('')}</d:prop></d:propfind>`;
const unfold = ics => ics.replace(/\r\n[ \t]/g, '').split(/\r?\n/);
const mask = l => l.replace(/mailto:[^;:\s]+/gi, 'mailto:<addr>').replace(/[^\s<>"';:]+@[^\s<>"';:]+/g, '<addr>');
const sleep = s => new Promise(r => setTimeout(r, s * 1000));
const ICS = 'text/calendar; charset=utf-8';
const ok2 = s => s >= 200 && s < 300;
const stampNow = () => new Date().toISOString().slice(0, 19).replace(/[-:]/g, '') + 'Z';

const root = await dav('PROPFIND', ROOT, { body: PF(['d:current-user-principal']), headers: { Depth: '0' } });
const principal = abs(el(el(root.text, 'current-user-principal'), 'href').trim());
const pp = await dav('PROPFIND', principal, { body: PF(['c:calendar-home-set', 'c:calendar-user-address-set']), headers: { Depth: '0' } });
const home = abs(el(el(pp.text, 'calendar-home-set'), 'href').trim());
const me = [...(el(pp.text, 'calendar-user-address-set') ?? '').matchAll(/<(?:[\w-]+:)?href>([^<]+)</g)].map(m => m[1].trim()).find(a => /^mailto:/i.test(a));
if (!me) { console.error('the principal lists no mailto: calendar-user address'); process.exit(1); }
const session = await getSession();

const RUN_START = Date.now();
const STAMP = RUN_START;
const cal = new URL(`zz-schedule-agent-probe-${STAMP}/`, home).href;

// --- iCalendar builders and edits -----------------------------------------------------------
const NONE = ';SCHEDULE-AGENT=NONE';
function build(c) {
  const head = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//fastmail-mcp//schedule-agent-probe//EN',
    'BEGIN:VEVENT', `UID:${c.uid}`, `DTSTAMP:${stampNow()}`, 'SEQUENCE:0',
    `DTSTART:${c.date ?? `202708${c.day}`}T000000Z`, `DTEND:${c.date ?? `202708${c.day}`}T010000Z`, `SUMMARY:zz schedule-agent probe ${c.label} ${STAMP}`];
  const people = c.kind === 'org'
    ? [`ORGANIZER;CN=Probe Organiser:${me}`,
       `ATTENDEE;CN=Probe Guest;PARTSTAT=NEEDS-ACTION;RSVP=TRUE;ROLE=REQ-PARTICIPANT${c.createNone ? NONE : ''}:mailto:${c.addr}`]
    : [`ORGANIZER;CN=Probe Organiser:mailto:${c.addr}`,
       `ATTENDEE;CN=Probe Organiser;PARTSTAT=ACCEPTED;ROLE=CHAIR:mailto:${c.addr}`,
       `ATTENDEE;PARTSTAT=NEEDS-ACTION;RSVP=TRUE;ROLE=REQ-PARTICIPANT:${me}`];
  return [...head, ...people, 'END:VEVENT', 'END:VCALENDAR'].join('\r\n') + '\r\n';
}
const isProp = (l, n) => l.toUpperCase().startsWith(n + ':') || l.toUpperCase().startsWith(n + ';');
const isGuest = (l, addr) => isProp(l, 'ATTENDEE') && l.toLowerCase().includes(`mailto:${addr.toLowerCase()}`);
// A round-trip edit of the stored copy: bump SEQUENCE and DTSTAMP, then apply the case's change.
function roundTrip(stored, change) {
  let lines = unfold(stored).filter(l => l !== '');
  const seq = Number(lines.find(l => isProp(l, 'SEQUENCE'))?.split(':').pop() ?? 0) + 1;
  if (lines.some(l => isProp(l, 'SEQUENCE'))) lines = lines.map(l => isProp(l, 'SEQUENCE') ? `SEQUENCE:${seq}` : l);
  else lines.splice(lines.findIndex(l => isProp(l, 'UID')) + 1, 0, `SEQUENCE:${seq}`);
  lines = lines.map(l => isProp(l, 'DTSTAMP') ? `DTSTAMP:${stampNow()}` : l);
  return change(lines).join('\r\n') + '\r\n';
}
const setSummary = s => lines => lines.map(l => isProp(l, 'SUMMARY') ? `SUMMARY:${s}` : l);
const dropNone = addr => lines => lines.map(l => isGuest(l, addr) ? l.replace(/;SCHEDULE-AGENT=NONE(?=[;:])/i, '') : l);
const addNone = addr => lines => lines.map(l => isGuest(l, addr) && !/;SCHEDULE-AGENT=/i.test(l) ? l.replace(/^ATTENDEE/i, `ATTENDEE${NONE}`) : l);
function facts(ics, addr) {
  const l = unfold(ics).find(x => isGuest(x, addr));
  if (!l) return { guestLine: false };
  const params = l.slice(0, l.toLowerCase().indexOf('mailto:'));
  return {
    guestLine: true,
    agent: params.match(/;SCHEDULE-AGENT=([^;:]+)/i)?.[1] ?? 'default',
    scheduleStatus: params.match(/;SCHEDULE-STATUS="?([\d.,]+)/i)?.[1] ?? 'none',
  };
}
// Received copies: SCHEDULE-STATUS on ORGANIZER says a reply was scheduled (RFC 6638 3.2.9).
function organizerFacts(ics) {
  const l = unfold(ics).find(x => isProp(x, 'ORGANIZER'));
  if (!l) return { organizerLine: false };
  const params = l.slice(0, l.toLowerCase().indexOf('mailto:'));
  return { organizerLine: true, scheduleStatus: params.match(/;SCHEDULE-STATUS="?([\d.,]+)/i)?.[1] ?? 'none' };
}
const readFacts = (c, ics) => c.kind === 'org' ? facts(ics, c.addr) : organizerFacts(ics);
const withHeaders = (name, h) => Object.keys(h).length ? `${name} (${Object.entries(h).map(([k, v]) => `${k}: ${v}`).join(', ')})` : name;

// --- cases ----------------------------------------------------------------------------------
const mk = (label, kind, day, extra) => {
  const lp = kind === 'org' ? `${label.toLowerCase()}-${STAMP}` : `${label.toLowerCase()}-org-${STAMP}`;
  return { label, kind, day, lp, addr: `${lp}@probe.invalid`, uid: `zz-schedule-agent-${label.toLowerCase()}-${STAMP}@probe.invalid`,
    steps: [], createHeaders: {}, deleteHeaders: {}, statuses: [], reads: [], ...extra };
};
const SEF = { 'Scheduling-Enabled': 'F' };
const ALL_CASES = [
  mk('O1', 'org', '02', { note: 'control: default agent', steps: [['summary-only PUT', c => setSummary(`zz schedule-agent probe O1 ${STAMP} edited`)]] }),
  mk('O2', 'org', '03', { note: 'SCHEDULE-AGENT=NONE throughout', createNone: true, steps: [['summary-only PUT', c => setSummary(`zz schedule-agent probe O2 ${STAMP} edited`)]] }),
  mk('O3', 'org', '04', { note: 'NONE on create, then NONE removed', createNone: true, steps: [['PUT dropping NONE', c => dropNone(c.addr)]] }),
  mk('O4', 'org', '05', { note: 'default on create, then NONE added', steps: [['PUT adding NONE', c => addNone(c.addr)]] }),
  mk('O5', 'org', '06', { note: 'default, DELETE with Scheduling-Enabled: F', deleteHeaders: { 'Scheduling-Enabled': 'F' } }),
  mk('A1', 'recv', '07', { note: 'received invitation, plain DELETE (control)' }),
  mk('A2', 'recv', '08', { note: 'received invitation, DELETE with Schedule-Reply: F', deleteHeaders: { 'Schedule-Reply': 'F' } }),
  // Added after run 1 (2026-12-17), one variable each.
  mk('O6', 'org', '09', { note: 'default, summary-only PUT and DELETE both with Scheduling-Enabled: F', deleteHeaders: SEF,
    steps: [['summary-only PUT', c => setSummary(`zz schedule-agent probe O6 ${STAMP} edited`), SEF]] }),
  mk('O7', 'org', '10', { note: 'default, PUT adding NONE, DELETE with Scheduling-Enabled: F', deleteHeaders: SEF,
    steps: [['PUT adding NONE', c => addNone(c.addr)]] }),
  mk('O8', 'org', '11', { note: 'default, create and DELETE with Scheduling-Enabled: F', createHeaders: SEF, deleteHeaders: SEF }),
  mk('A3', 'recv', '12', { note: 'received invitation, summary-only PUT, DELETE with Schedule-Reply: F', deleteHeaders: { 'Schedule-Reply': 'F' },
    steps: [['summary-only PUT', c => setSummary(`zz schedule-agent probe A3 ${STAMP} edited`)]] }),
  // Added after run 2: events that have already ended.
  mk('P1', 'org', null, { note: 'ended event, default agent, plain DELETE', date: '20250809' }),
  mk('P2', 'recv', null, { note: 'ended received invitation, plain DELETE', date: '20250810' }),
];
const pick = (argVal('--cases') ?? process.env.SCHEDULE_PROBE_CASES ?? '').split(',').map(s => s.trim().toUpperCase()).filter(Boolean);
const unknown = pick.filter(l => !ALL_CASES.some(c => c.label === l));
if (unknown.length) { console.error(`unknown case(s): ${unknown.join(', ')}; known: ${ALL_CASES.map(c => c.label).join(', ')}`); process.exit(1); }
const wanted = new Set(pick);
if (pick.length) {
  if (ALL_CASES.some(c => wanted.has(c.label) && c.kind === 'org')) wanted.add('O1');
  if (ALL_CASES.some(c => wanted.has(c.label) && c.kind === 'recv')) wanted.add('A1');
}
const CASES = pick.length ? ALL_CASES.filter(c => wanted.has(c.label)) : ALL_CASES;
console.log(`cases: ${CASES.map(c => c.label).join(', ')}`);

async function runCase(c) {
  const href = new URL(`${c.uid}.ics`, cal).href;
  const p = await dav('PUT', href, { body: build(c), headers: { 'Content-Type': ICS, 'If-None-Match': '*', ...c.createHeaders } });
  c.statuses.push([withHeaders('create', c.createHeaders), p.status]);
  check(`${c.label} created`, p.status === 201, `HTTP ${p.status}`);
  if (!ok2(p.status)) return;
  let g = await dav('GET', href);
  c.reads.push(['after create', g.status, readFacts(c, g.text)]);
  for (const [name, mkChange, hdrs = {}] of c.steps) {
    const etag = g.headers.get('etag');
    const u = await dav('PUT', href, { body: roundTrip(g.text, mkChange(c)), headers: { 'Content-Type': ICS, ...(etag ? { 'If-Match': etag } : {}), ...hdrs } });
    c.statuses.push([withHeaders(name, hdrs), u.status]);
    g = await dav('GET', href);
    c.reads.push([`after ${name}`, g.status, readFacts(c, g.text)]);
  }
  const etag = g.headers.get('etag');
  const d = await dav('DELETE', href, { headers: { ...(etag ? { 'If-Match': etag } : {}), ...c.deleteHeaders } });
  c.statuses.push([withHeaders('delete', c.deleteHeaders), d.status]);
}

let made = false;
try {
  const m = await dav('MKCALENDAR', cal, { body: `<c:mkcalendar xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav"><d:set><d:prop><d:displayname>zz schedule-agent probe</d:displayname><c:supported-calendar-component-set><c:comp name="VEVENT"/></c:supported-calendar-component-set></d:prop></d:set></c:mkcalendar>` });
  check('MKCALENDAR accepted (never falls back to a real calendar)', m.status === 201, `HTTP ${m.status}`);
  if (m.status !== 201) throw new Error('no temporary calendar');
  made = true;
  for (const c of CASES) {
    try { await runCase(c); } catch (e) { c.error = mask(String(e?.message ?? e)); }
  }
} finally {
  if (made) {
    const l = await dav('PROPFIND', cal, { body: PF(['d:getetag']), headers: { Depth: '1' } });
    const left = [...l.text.matchAll(/<(?:[\w-]+:)?href>([^<]+)</g)].map(x => abs(x[1].trim())).filter(h => h !== cal).length;
    check('temporary calendar empty before its delete (so the delete sends nothing)', l.status === 207 && left === 0, `HTTP ${l.status}, ${left} resource(s) left`);
    const d = await dav('DELETE', cal);
    check('temporary calendar deleted', d.status === 204 || d.status === 200, `HTTP ${d.status}`);
  }
}

// --- bounces --------------------------------------------------------------------------------
const after = new Date(RUN_START - 120_000).toISOString().replace(/\.\d{3}Z$/, 'Z');
const seen = new Map(); // email id -> { label, bounce, email }
const walk = (part, f) => { if (!part) return; f(part); for (const s of part.subParts ?? []) walk(s, f); };
const types = part => { const t = []; walk(part, p => t.push((p.type ?? '').toLowerCase())); return t; };

async function poll() {
  const terms = [...CASES.map(c => c.lp), String(STAMP)];
  const q = await jmap(session, terms.map((t, i) => ['Email/query', { accountId: session.accountId, filter: { text: t, after }, limit: 100 }, `q${i}`]));
  const ids = [...new Set(q.methodResponses.filter(r => r[0] === 'Email/query').flatMap(r => r[1].ids ?? []))].filter(id => !seen.has(id));
  if (!ids.length) return;
  const got = await jmap(session, [['Email/get', { accountId: session.accountId, ids, properties: ['id', 'blobId', 'receivedAt', 'mailboxIds', 'bodyStructure'] }, 'g']]);
  for (const e of got.methodResponses[0][1].list ?? []) {
    const raw = (await downloadBlob(session, e.blobId, 'message.eml', 'message/rfc822')).toString('latin1').toLowerCase();
    const label = CASES.find(c => raw.includes(c.addr.toLowerCase()))?.label ?? null;
    const t = types(e.bodyStructure);
    seen.set(e.id, { label, bounce: t.includes('message/delivery-status') || t.includes('multipart/report'), email: e });
  }
}
const bouncesFor = label => [...seen.values()].filter(s => s.label === label && s.bounce).sort((a, b) => a.email.receivedAt.localeCompare(b.email.receivedAt));
const has = l => CASES.some(c => c.label === l);
const controlsIn = () => (!has('O1') || bouncesFor('O1').length >= 3) && (!has('A1') || bouncesFor('A1').length >= 1);

// METHOD and attendee PARTSTATs of the original a bounce carries: a text/calendar part either
// directly in the bounce, or inside its attached message/rfc822 (parsed with Email/parse).
async function originalCalendar(email) {
  let calPart = null, rfc822 = null, headersOnly = false;
  walk(email.bodyStructure, p => {
    const t = (p.type ?? '').toLowerCase();
    if (t === 'text/calendar' && !calPart) calPart = p;
    if (t === 'message/rfc822' && !rfc822) rfc822 = p;
    if (t === 'text/rfc822-headers') headersOnly = true;
  });
  if (!calPart && rfc822) {
    const r = await jmap(session, [['Email/parse', { accountId: session.accountId, blobIds: [rfc822.blobId], properties: ['bodyStructure'] }, 'p']]);
    walk(r.methodResponses[0][1].parsed?.[rfc822.blobId]?.bodyStructure, p => { if (!calPart && (p.type ?? '').toLowerCase() === 'text/calendar') calPart = p; });
  }
  if (!calPart) return rfc822 ? 'original has no text/calendar' : headersOnly ? 'headers-only original' : 'no original attached';
  const ics = unfold((await downloadBlob(session, calPart.blobId, 'invite.ics', 'text/calendar')).toString('utf8'));
  const method = ics.find(l => isProp(l, 'METHOD'))?.split(':').pop() ?? '?';
  const ps = ics.filter(l => isProp(l, 'ATTENDEE')).map(l => l.match(/;PARTSTAT=([^;:]+)/i)?.[1]).filter(Boolean);
  return method + (method.toUpperCase() === 'REPLY' ? ` PARTSTAT=${ps.join('/') || 'none'}` : '');
}

if (made) {
  const deadline = Date.now() + TIMEOUT_S * 1000;
  console.log(`polling for bounces (timeout ${TIMEOUT_S}s, then ${GRACE_S}s grace)`);
  for (;;) {
    try { await poll(); } catch (e) { console.log(`poll error: ${mask(String(e?.message ?? e))}`); }
    if (controlsIn() || Date.now() >= deadline) break;
    await sleep(POLL_S);
  }
  console.log(`controls arrived before grace: ${controlsIn() ? 'yes' : 'no'}; waiting ${GRACE_S}s`);
  await sleep(GRACE_S);
  try { await poll(); } catch (e) { console.log(`poll error: ${mask(String(e?.message ?? e))}`); }

  for (const c of CASES) {
    console.log(`\n${c.label} (${c.note})`);
    console.log(`  HTTP: ${c.statuses.map(([n, s]) => `${n} ${s}`).join(', ') || 'none'}${c.error ? `; error: ${c.error}` : ''}`);
    for (const [when, s, f] of c.reads) {
      if (c.kind === 'org') console.log(`  RESULT ${c.label} read ${when} (HTTP ${s}): guest line ${f.guestLine ? 'present' : 'absent'}${f.guestLine ? `, SCHEDULE-AGENT ${f.agent}, SCHEDULE-STATUS ${f.scheduleStatus}` : ''}`);
      else console.log(`  RESULT ${c.label} read ${when} (HTTP ${s}): ORGANIZER line ${f.organizerLine ? `present, SCHEDULE-STATUS ${f.scheduleStatus}` : 'absent'}`);
    }
    const b = bouncesFor(c.label);
    const control = c.kind === 'org' ? bouncesFor('O1').length >= 3 : bouncesFor('A1').length >= 1;
    const isControl = c.label === 'O1' || c.label === 'A1';
    const methods = [];
    for (const s of b) {
      try { methods.push(await originalCalendar(s.email)); } catch (e) { methods.push(`unread (${mask(String(e?.message ?? e))})`); }
    }
    console.log(`  RESULT ${c.label} bounces: ${b.length}${b.length === 0 && !isControl ? ` (control arrived: ${control ? 'yes' : 'no'})` : ''}${methods.length ? ' - ' + methods.join(', ') : ''}`);
  }
  const strays = [...seen.values()].filter(s => !s.label || !s.bounce).length;
  console.log(`\nmatched messages that are not a case bounce (left untouched): ${strays}`);

  const mine = [...seen.entries()].filter(([, s]) => s.label && s.bounce).map(([id]) => id);
  if (mine.length) {
    const mb = await jmap(session, [['Mailbox/get', { accountId: session.accountId, properties: ['id', 'role'] }, 'm']]);
    const trash = mb.methodResponses[0][1].list.find(x => x.role === 'trash')?.id;
    if (!trash) console.log('no mailbox with role trash; bounces left in place');
    else {
      const upd = Object.fromEntries(mine.map(id => [id, { mailboxIds: { [trash]: true } }]));
      const r = await jmap(session, [['Email/set', { accountId: session.accountId, update: upd }, 's']]);
      const res = r.methodResponses[0][1];
      const moved = Object.keys(res.updated ?? {}).length;
      check('every matched bounce moved to Trash', moved === mine.length, `${moved} of ${mine.length} moved${res.notUpdated ? `, ${Object.keys(res.notUpdated).length} refused` : ''}`);
    }
  } else console.log('no bounces matched; nothing moved');
}
process.exit(failures() ? 1 : 0);
