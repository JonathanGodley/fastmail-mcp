// What this probe settles
// -----------------------
// What a reminder (a VALARM) looks like on Fastmail's CalDAV, before this server reads or
// writes one (#200), and then that the built server's reminders tools do what they say. Phases:
//
//   survey   READ-ONLY. Over every calendar: how many events carry a VALARM, a histogram of
//            alarm shapes (ACTION, the form of TRIGGER, the property names, whether an
//            alarm's ATTENDEE is the CalDAV login), how many events carry
//            X-JMAP-USEDEFAULTALERTS, and whether each calendar declares a default alarm.
//            Output is counts, property names and durations only.
//   create   Mints a collection, gives it a default alarm of -PT17M (a value nothing else
//            writes, so an injected default is recognisable), and PUTs the cases below. Then
//            round-trips three of them the way update_calendar_event would. Leaves everything
//            in place, so a person can add events of their own in the Fastmail client.
//   update   Q1-Q7: what a second PUT does to an event that follows its calendar's defaults
//            (alarms added, removed or stripped, the flag kept, set or dropped). Mints a
//            collection and deletes it.
//   server   Through the BUILT server (run npm run build first): create with reminders
//            omitted, [] and a pop-up plus an email; an update that adds; the read list passed
//            back unchanged; a removal refused without replaceReminders and applied with it;
//            an add on an event following the defaults; then that each unit and each
//            all-day form is stored as the web client stores it, reads back as written, and
//            that the form for the other kind of event is refused. Mints a collection and
//            deletes it.
//   dump     Prints every event in the minted collections, raw: the first-party reference
//            the cases are diffed against.
//   cleanup  Deletes every collection this probe minted.
//
// The cases, each one event 60 days ahead, no attendees, so the scheduling layer mails no one:
//   P1 no alarm, no flag                  is a default alarm added to a plain PUT?
//   P2 X-JMAP-USEDEFAULTALERTS:TRUE       is the default added when the flag asks for it?
//   P3 DISPLAY alarm, -PT30M              what is stored and what the server adds to it
//   P4 EMAIL alarm, ATTENDEE = the login  the same, for mail to the account itself
//   P5 EMAIL alarm, no ATTENDEE           whether the server accepts it or fills one in
//   P6 flag TRUE and a DISPLAY -PT45M     which wins, or both
//   P7 flag TRUE, then PUT back as read with a new SUMMARY   does a round trip double it?
//   P8 flag TRUE, then PUT back with its alarms replaced by -PT5M, flag kept
//   P9 flag TRUE, then PUT back with its alarms replaced by -PT5M, flag removed
//
// An email alarm is mail the server sends at the trigger time. Every case is 60 days out and
// `cleanup` removes it, so none fires unless the collection is left for two months.
//
// Run: python scripts/probes/run-probe.py calendar-alarms.probe.mjs <survey|create|update|server|dump|cleanup>
// Output redacts the login and every email-shaped string; `create` and `dump` print test
// data and server-assigned ids, so quote from them only what CONTRIBUTING.md permits.
import { makeChecker } from './probelib.mjs';

const USERNAME = process.env.FASTMAIL_CALDAV_USERNAME, PASSWORD = process.env.FASTMAIL_CALDAV_PASSWORD;
if (!USERNAME || !PASSWORD) { console.error('FAIL  FASTMAIL_CALDAV_USERNAME / FASTMAIL_CALDAV_PASSWORD not set; run through run-probe.py'); process.exit(1); }
const MODE = process.argv[2];
if (!['survey', 'create', 'update', 'server', 'dump', 'cleanup'].includes(MODE)) { console.error('FAIL  first argument must be survey, create, update, server, dump or cleanup'); process.exit(1); }

const { check, failures } = makeChecker();
const ROOT = 'https://caldav.fastmail.com/dav/';
const AUTH = 'Basic ' + Buffer.from(`${USERNAME}:${PASSWORD}`).toString('base64');
const CAL_NAME = 'MCP reminders probe';
const MINTED_PREFIX = 'mcp-200-';
const WRITES = MODE === 'create' || MODE === 'update' || MODE === 'server' || MODE === 'cleanup';

const redact = s => String(s).split(USERNAME).join('<account>').replace(/[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/g, '<email>');
const isMinted = url => (new URL(url).pathname.split('/').filter(Boolean).at(-1) ?? '').startsWith(MINTED_PREFIX);

async function dav(method, url, { body, headers = {}, type = 'text/xml;charset=UTF-8' } = {}) {
  if (!['PROPFIND', 'REPORT', 'GET'].includes(method)) {
    // A write reaches only a collection this probe minted, and only in a writing phase.
    if (!WRITES || !new URL(url).pathname.split('/').some(seg => seg.startsWith(MINTED_PREFIX))) throw new Error(`refusing ${method} outside a minted collection`);
  }
  const res = await fetch(url, { method, redirect: 'error', headers: { Authorization: AUTH, ...(body !== undefined ? { 'Content-Type': type } : {}), ...headers }, body });
  return { status: res.status, text: await res.text() };
}
const el = (xml, name) => xml.match(new RegExp(`<(?:[\\w-]+:)?${name}(?:\\s[^>]*)?>([\\s\\S]*?)<\\/(?:[\\w-]+:)?${name}>`))?.[1];
const elAll = (xml, name) => [...xml.matchAll(new RegExp(`<(?:[\\w-]+:)?${name}(?:\\s[^>]*)?>([\\s\\S]*?)<\\/(?:[\\w-]+:)?${name}>`, 'g'))].map(m => m[1]);
const abs = href => new URL(href, ROOT).href;
const ENT = t => t.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#(\d+);/g, (_, n) => String.fromCharCode(+n)).replace(/&amp;/g, '&');
const unescapeXml = s => { let out = '', at = 0; for (const m of s.matchAll(/<!\[CDATA\[([\s\S]*?)\]\]>/g)) { out += ENT(s.slice(at, m.index)) + m[1]; at = m.index + m[0].length; } return out + ENT(s.slice(at)); };
const PROPFIND = props => `<?xml version="1.0" encoding="utf-8"?>\n<d:propfind xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav"><d:prop>${props.map(p => `<${p}/>`).join('')}</d:prop></d:propfind>`;
const ALL_EVENTS = `<?xml version="1.0" encoding="utf-8"?>\n<c:calendar-query xmlns:c="urn:ietf:params:xml:ns:caldav" xmlns:d="DAV:"><d:prop><d:getetag/><c:calendar-data/></d:prop><c:filter><c:comp-filter name="VCALENDAR"><c:comp-filter name="VEVENT"/></c:comp-filter></c:filter></c:calendar-query>`;

async function discoverHome() {
  const principal = el(el((await dav('PROPFIND', ROOT, { body: PROPFIND(['d:current-user-principal']), headers: { Depth: '0' } })).text, 'current-user-principal') ?? '', 'href');
  if (!principal) throw new Error('could not read current-user-principal');
  const home = el(el((await dav('PROPFIND', abs(principal.trim()), { body: PROPFIND(['c:calendar-home-set']), headers: { Depth: '0' } })).text, 'calendar-home-set') ?? '', 'href');
  if (!home) throw new Error('could not read calendar-home-set');
  return abs(home.trim());
}
async function listCollections(homeUrl) {
  const pf = await dav('PROPFIND', homeUrl, { body: PROPFIND(['d:displayname', 'd:resourcetype', 'c:default-alarm-vevent-datetime', 'c:default-alarm-vevent-date']), headers: { Depth: '1' } });
  const out = [];
  for (const block of elAll(pf.text, 'response')) {
    const href = (el(block, 'href') ?? '').trim();
    if (!href || abs(href) === homeUrl || !/calendar[\s/>]/.test(el(block, 'resourcetype') ?? '')) continue;
    out.push({
      url: abs(href), name: unescapeXml(el(block, 'displayname') ?? ''),
      defaultTimed: unescapeXml(el(block, 'default-alarm-vevent-datetime') ?? ''), defaultAllDay: unescapeXml(el(block, 'default-alarm-vevent-date') ?? ''),
    });
  }
  return out;
}
async function fetchResources(calendarUrl) {
  const res = await dav('REPORT', calendarUrl, { body: ALL_EVENTS, headers: { Depth: '1' } });
  return elAll(res.text, 'response').map(block => ({ href: (el(block, 'href') ?? '').trim(), data: unescapeXml(el(block, 'calendar-data') ?? '') })).filter(r => r.data);
}

// Unfolded lines of every VALARM in a payload, one array per alarm.
const unfold = data => data.replace(/\r\n/g, '\n').replace(/\n[ \t]/g, '').split('\n');
function alarmsOf(data) {
  const alarms = []; let cur = null;
  for (const line of unfold(data)) {
    if (/^BEGIN:VALARM$/i.test(line.trim())) cur = [];
    else if (/^END:VALARM$/i.test(line.trim())) { if (cur) alarms.push(cur); cur = null; }
    else if (cur) cur.push(line);
  }
  return alarms;
}
const propName = line => line.split(/[;:]/)[0].toUpperCase();
const valueOf = line => line.slice(line.indexOf(':') + 1);
// A shape carries no content: ACTION, the trigger (a duration, or the word "absolute"), the
// trigger's parameters, the sorted property names, and whether an ATTENDEE is the login.
function shapeOf(alarm, eventSummary) {
  const find = name => alarm.find(l => propName(l) === name);
  const same = name => find(name) === undefined ? 'absent' : valueOf(find(name)) === eventSummary;
  const trigger = find('TRIGGER') ?? '';
  const params = trigger.slice(0, trigger.indexOf(':')).split(';').slice(1).join(';');
  const attendees = alarm.filter(l => propName(l) === 'ATTENDEE');
  const names = alarm.map(l => { const n = propName(l); return /^X-/.test(n) || ['ACTION', 'TRIGGER', 'DESCRIPTION', 'SUMMARY', 'ATTENDEE', 'UID', 'ACKNOWLEDGED', 'REPEAT', 'DURATION', 'ATTACH', 'RELATED-TO'].includes(n) ? n : '<other>'; });
  return [
    `ACTION=${/^[A-Z-]+$/i.test(valueOf(find('ACTION') ?? ':')) ? valueOf(find('ACTION') ?? ':').toUpperCase() : '<other>'}`,
    `TRIGGER${params ? `;${params.replace(/=[^;]*@[^;]*/g, '=<email>')}` : ''}=${/^[-+]?P[0-9WDTHMS]+$/i.test(valueOf(trigger)) ? valueOf(trigger) : 'absolute'}`,
    `props=${[...new Set(names)].sort().join(',')}`,
    attendees.length ? `attendeeIsLogin=${attendees.every(l => valueOf(l).toLowerCase() === `mailto:${USERNAME.toLowerCase()}`)}` : 'noAttendee',
    `descriptionIsEventSummary=${same('DESCRIPTION')}`,
    `summaryIsEventSummary=${same('SUMMARY')}`,
    `uidIsJmapId=${find('UID') === undefined ? 'absent' : valueOf(find('UID')) === valueOf(find('X-JMAP-ID') ?? ':')}`,
  ].join(' | ');
}
const defaultShape = xml => { const a = alarmsOf(xml); return a.length ? a.map(shapeOf).join(' ;; ') : (xml.trim() ? 'present, no VALARM parsed' : 'none'); };

async function survey() {
  const cals = await listCollections(await discoverHome());
  let events = 0, withAlarm = 0, withFlagTrue = 0, withFlagOther = 0, flagAndAlarm = 0;
  const shapes = new Map(), perEvent = new Map(), defaults = new Map();
  for (const cal of cals) {
    const key = `timed: ${defaultShape(cal.defaultTimed)} || all-day: ${defaultShape(cal.defaultAllDay)}`;
    defaults.set(key, (defaults.get(key) ?? 0) + 1);
    for (const r of await fetchResources(cal.url)) {
      events++;
      const alarms = alarmsOf(r.data);
      const flag = unfold(r.data).filter(l => propName(l) === 'X-JMAP-USEDEFAULTALERTS');
      const flagTrue = flag.some(l => /:TRUE$/i.test(l));
      if (flagTrue) withFlagTrue++; else if (flag.length) withFlagOther++;
      if (alarms.length) withAlarm++;
      if (alarms.length && flagTrue) flagAndAlarm++;
      perEvent.set(alarms.length, (perEvent.get(alarms.length) ?? 0) + 1);
      // The event's own SUMMARY is the first one outside any VALARM.
      const summaryLine = unfold(stripAlarms(r.data)).find(l => propName(l) === 'SUMMARY');
      const eventSummary = summaryLine === undefined ? undefined : valueOf(summaryLine);
      for (const a of alarms) { const s = shapeOf(a, eventSummary).replace(/TRIGGER(;[^=|]*=[^=|]*)?=[^ ]+/, m => m.replace(/=[^=]+$/, '=<duration>')); shapes.set(s, (shapes.get(s) ?? 0) + 1); }
    }
  }
  console.log(`calendars ${cals.length}; event resources ${events}; with a VALARM ${withAlarm}; flag TRUE ${withFlagTrue}; flag other ${withFlagOther}; flag TRUE and a VALARM ${flagAndAlarm}`);
  console.log('alarms per resource: ' + [...perEvent].sort((a, b) => a[0] - b[0]).map(([n, c]) => `${n}:${c}`).join('  '));
  console.log('\ncalendar default alarms (count of calendars per shape):');
  for (const [k, c] of defaults) console.log(`  ${c}  ${k}`);
  console.log('\nalarm shapes (count):');
  for (const [s, c] of [...shapes].sort((a, b) => b[1] - a[1])) console.log(`  ${c}  ${s}`);
  check('the survey read at least one event', events > 0);
}

const stamp = () => new Date().toISOString().replace(/[-:]/g, '').replace(/\.\d{3}/, '');
function eventICal(uid, title, extra) {
  const day = new Date(Date.now() + 60 * 86400000).toISOString().slice(0, 10).replace(/-/g, '');
  return ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//fastmail-mcp//probe//EN', 'BEGIN:VEVENT', `UID:${uid}`, `DTSTAMP:${stamp()}`,
    `DTSTART:${day}T010000Z`, `DTEND:${day}T020000Z`, `SUMMARY:${title}`, ...extra, 'END:VEVENT', 'END:VCALENDAR', ''].join('\r\n');
}
const FLAG = 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE';
const DISPLAY = trigger => ['BEGIN:VALARM', 'ACTION:DISPLAY', `TRIGGER:${trigger}`, 'DESCRIPTION:Reminder', 'END:VALARM'];
const EMAIL = attendee => ['BEGIN:VALARM', 'ACTION:EMAIL', 'TRIGGER:-PT30M', 'SUMMARY:Reminder', 'DESCRIPTION:Reminder', ...(attendee ? [`ATTENDEE:mailto:${USERNAME}`] : []), 'END:VALARM'];
const CASES = [
  ['P1', 'MCP-200 P1 plain', []],
  ['P2', 'MCP-200 P2 flag', [FLAG]],
  ['P3', 'MCP-200 P3 display', DISPLAY('-PT30M')],
  ['P4', 'MCP-200 P4 email self', EMAIL(true)],
  ['P5', 'MCP-200 P5 email bare', EMAIL(false)],
  ['P6', 'MCP-200 P6 flag and display', [FLAG, ...DISPLAY('-PT45M')]],
  ['P7', 'MCP-200 P7 flag round trip', [FLAG]],
  ['P8', 'MCP-200 P8 flag kept alarms replaced', [FLAG]],
  ['P9', 'MCP-200 P9 flag dropped alarms replaced', [FLAG]],
];
const stripAlarms = data => data.replace(/BEGIN:VALARM[\s\S]*?END:VALARM\r?\n/gi, '');
const show = (label, data) => { console.log(`--- ${label}`); console.log(redact(data.replace(/\r\n/g, '\n').trim())); };
const report = (label, data) => {
  const flag = unfold(data).filter(l => propName(l) === 'X-JMAP-USEDEFAULTALERTS').map(l => l.replace(/^[^;:]*/, 'flag')).join(',') || 'no flag';
  console.log(`RECORD ${label}: ${alarmsOf(data).length} alarm(s); ${flag}; triggers ${alarmsOf(data).map(a => valueOf(a.find(l => propName(l) === 'TRIGGER') ?? ':?')).join(',') || '-'}`);
};

async function create() {
  const homeUrl = await discoverHome();
  if ((await listCollections(homeUrl)).some(c => c.name === CAL_NAME && !isMinted(c.url))) { check('no real calendar carries the probe name', false); return; }
  const calUrl = new URL(`${MINTED_PREFIX}${Date.now()}/`, homeUrl).href;
  const mk = await dav('MKCALENDAR', calUrl, { body: `<?xml version="1.0" encoding="utf-8"?>\n<c:mkcalendar xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav"><d:set><d:prop><d:displayname>${CAL_NAME}</d:displayname><c:supported-calendar-component-set><c:comp name="VEVENT"/></c:supported-calendar-component-set></d:prop></d:set></c:mkcalendar>` });
  check('MKCALENDAR created the collection', mk.status >= 200 && mk.status < 300, `HTTP ${mk.status}`);
  if (!(mk.status >= 200 && mk.status < 300)) return;

  const alarmXml = ['BEGIN:VALARM', 'ACTION:DISPLAY', 'TRIGGER:-PT17M', 'DESCRIPTION:Default', 'END:VALARM', ''].join('\r\n');
  const pp = await dav('PROPPATCH', calUrl, { body: `<?xml version="1.0" encoding="utf-8"?>\n<d:propertyupdate xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav"><d:set><d:prop><c:default-alarm-vevent-datetime>${alarmXml}</c:default-alarm-vevent-datetime></d:prop></d:set></d:propertyupdate>` });
  console.log(`RECORD PROPPATCH default alarm: HTTP ${pp.status}; propstat ${elAll(pp.text, 'status').map(s => s.trim()).join(' / ') || '-'}`);
  const back = (await listCollections(homeUrl)).find(c => c.url === calUrl);
  console.log(`RECORD collection default after PROPPATCH: ${defaultShape(back?.defaultTimed ?? '')}`);

  const urls = {};
  for (const [id, title, extra] of CASES) {
    const uid = `mcp-200-${id.toLowerCase()}-${Date.now()}@probe.invalid`;
    urls[id] = `${calUrl}${encodeURIComponent(uid)}.ics`;
    const put = await dav('PUT', urls[id], { body: eventICal(uid, title, extra), type: 'text/calendar;charset=UTF-8', headers: { 'If-None-Match': '*' } });
    check(`${id} PUT accepted`, put.status >= 200 && put.status < 300, `HTTP ${put.status}${put.status >= 400 ? ' ' + redact(put.text).slice(0, 300) : ''}`);
  }
  const read = async id => (await dav('GET', urls[id])).text;
  for (const [id] of CASES) { const data = await read(id); report(`${id} as stored`, data); show(id, data); }

  // The three round trips, each from the bytes a GET returned, as update_calendar_event works.
  const p7 = await read('P7');
  console.log(`RECORD P7 PUT back as read, new SUMMARY: HTTP ${(await dav('PUT', urls.P7, { body: p7.replace(/SUMMARY:[^\r\n]*/, 'SUMMARY:MCP-200 P7 retitled'), type: 'text/calendar;charset=UTF-8' })).status}`);
  const replaced = data => stripAlarms(data).replace(/END:VEVENT/, `${DISPLAY('-PT5M').join('\r\n')}\r\nEND:VEVENT`);
  const p8 = await read('P8');
  console.log(`RECORD P8 PUT, alarms replaced, flag kept: HTTP ${(await dav('PUT', urls.P8, { body: replaced(p8), type: 'text/calendar;charset=UTF-8' })).status}`);
  const p9 = await read('P9');
  console.log(`RECORD P9 PUT, alarms replaced, flag removed: HTTP ${(await dav('PUT', urls.P9, { body: replaced(p9).replace(/X-JMAP-USEDEFAULTALERTS[^\r\n]*\r?\n(?:[ \t][^\r\n]*\r?\n)*/gi, ''), type: 'text/calendar;charset=UTF-8' })).status}`);
  for (const id of ['P7', 'P8', 'P9']) { const data = await read(id); report(`${id} after its round trip`, data); show(`${id} after`, data); }
  console.log(`\nLeft in place in the calendar "${CAL_NAME}". Remove with: python scripts/probes/run-probe.py calendar-alarms.probe.mjs cleanup`);
}

// What an UPDATE does to the flag, which Cyrus handles apart from a create (upstream
// http_caldav.c, caldav_put_rewrite_usedefaultalerts). Each case is PUT, read, PUT again in
// the shape named, and read. The collection is deleted in the finally.
const FLAG_LINE = /X-JMAP-USEDEFAULTALERTS[^\r\n]*\r?\n(?:[ \t][^\r\n]*\r?\n)*/i;
const UPDATE_CASES = [
  ['Q1', 'flagged; PUT as read plus one explicit alarm', [FLAG], d => d.replace(/END:VEVENT/, `${DISPLAY('-PT5M').join('\r\n')}\r\nEND:VEVENT`)],
  ['Q2', 'flagged; PUT with flag FALSE, the default alarm kept without its default mark, plus one explicit alarm', [FLAG],
    d => d.replace(FLAG_LINE, 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:FALSE\r\n').replace(/X-JMAP-DEFAULT-ALARM[^\r\n]*\r?\n/i, '').replace(/END:VEVENT/, `${DISPLAY('-PT5M').join('\r\n')}\r\nEND:VEVENT`)],
  ['Q3', 'flagged; PUT with alarms stripped and a plain TRUE flag', [FLAG], d => stripAlarms(d).replace(FLAG_LINE, `${FLAG}\r\n`)],
  ['Q4', 'flagged; PUT with alarms stripped and flag FALSE', [FLAG], d => stripAlarms(d).replace(FLAG_LINE, 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:FALSE\r\n')],
  ['Q5', 'flagged; PUT with alarms stripped and the flag line removed', [FLAG], d => stripAlarms(d).replace(FLAG_LINE, '')],
  ['Q6', 'explicit alarm, no flag; PUT with alarms stripped and a plain TRUE flag', DISPLAY('-PT30M'), d => stripAlarms(d).replace(/END:VEVENT/, `${FLAG}\r\nEND:VEVENT`)],
  ['Q7', 'flagged; PUT as read with only the default alarm removed, flag as read', [FLAG], d => stripAlarms(d)],
];
async function update() {
  const homeUrl = await discoverHome();
  const calUrl = new URL(`${MINTED_PREFIX}${Date.now()}/`, homeUrl).href;
  const mk = await dav('MKCALENDAR', calUrl, { body: `<?xml version="1.0" encoding="utf-8"?>\n<c:mkcalendar xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav"><d:set><d:prop><d:displayname>${CAL_NAME}</d:displayname><c:supported-calendar-component-set><c:comp name="VEVENT"/></c:supported-calendar-component-set></d:prop></d:set></c:mkcalendar>` });
  check('MKCALENDAR created the collection', mk.status >= 200 && mk.status < 300, `HTTP ${mk.status}`);
  if (!(mk.status >= 200 && mk.status < 300)) return;
  try {
    for (const [id, label, extra, change] of UPDATE_CASES) {
      const uid = `mcp-200-${id.toLowerCase()}-${Date.now()}@probe.invalid`;
      const url = `${calUrl}${encodeURIComponent(uid)}.ics`;
      const put = await dav('PUT', url, { body: eventICal(uid, `MCP-200 ${id}`, extra), type: 'text/calendar;charset=UTF-8', headers: { 'If-None-Match': '*' } });
      const before = (await dav('GET', url)).text;
      report(`${id} as stored (create HTTP ${put.status})`, before);
      const second = await dav('PUT', url, { body: change(before), type: 'text/calendar;charset=UTF-8' });
      const after = (await dav('GET', url)).text;
      report(`${id} after: ${label} (HTTP ${second.status})`, after);
      console.log(`RECORD ${id} default marks after: ${(after.match(/X-JMAP-DEFAULT-ALARM/gi) ?? []).length}`);
    }
  } finally {
    const del = await dav('DELETE', calUrl);
    check('the collection was deleted', del.status >= 200 && del.status < 300, `HTTP ${del.status}`);
  }
}

// The tools themselves, through the BUILT server (dist/index.js via scripts/mcp-harness.mjs),
// which reads by REPORT and writes with If-Match. After each call the stored bytes are read
// raw and compared with what the tool said. The collection is deleted in the finally.
async function server() {
  const { fileURLToPath, pathToFileURL } = await import('node:url');
  const { join } = await import('node:path');
  const repo = fileURLToPath(new URL('../../', import.meta.url));
  const { createClient } = await import(pathToFileURL(join(repo, 'scripts', 'mcp-harness.mjs')).href);
  const homeUrl = await discoverHome();
  const calUrl = new URL(`${MINTED_PREFIX}${Date.now()}/`, homeUrl).href;
  const mk = await dav('MKCALENDAR', calUrl, { body: `<?xml version="1.0" encoding="utf-8"?>\n<c:mkcalendar xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav"><d:set><d:prop><d:displayname>${CAL_NAME}</d:displayname><c:supported-calendar-component-set><c:comp name="VEVENT"/></c:supported-calendar-component-set></d:prop></d:set></c:mkcalendar>` });
  check('MKCALENDAR created the collection', mk.status >= 200 && mk.status < 300, `HTTP ${mk.status}`);
  if (!(mk.status >= 200 && mk.status < 300)) return;
  const client = createClient({ env: process.env });
  try {
    await client.init();
    const listed = (await client.list())?.tools ?? [];
    const built = ['create_calendar_event', 'update_calendar_event'].every(n => listed.find(t => t.name === n)?.inputSchema?.properties?.reminders);
    check('the built server takes reminders on create and update', built);
    if (!built) return;
    const call = async (name, args) => {
      try {
        const r = await client.call(name, args);
        return { ok: !r?.isError, items: (r?.content ?? []).map(c => c.text ?? '') };
      } catch (e) { return { ok: false, items: [String(e?.message ?? e)] }; }
    };
    const day = new Date(Date.now() + 60 * 86400000).toISOString().slice(0, 10);
    const stored = async id => (await fetchResources(calUrl)).find(r => r.data.includes(`UID:${id}`))?.data ?? '';
    const facts = data => ({ alarms: alarmsOf(data).map(a => shapeOf(a)), flag: unfold(data).find(l => /^X-JMAP-USEDEFAULTALERTS/i.test(l))?.replace(/X-JMAP-ATAG=[^;:]*/i, 'X-JMAP-ATAG=*') ?? 'no flag line' });
    const got = async id => { const r = await call('get_calendar_event', { eventId: id }); try { const e = JSON.parse(r.items[0]); return { reminders: e.reminders ?? null, usesDefaultReminders: e.usesDefaultReminders ?? null }; } catch { return { unreadable: redact(r.items[0] ?? '').slice(0, 200) }; } };
    const make = async (label, reminders) => {
      const r = await call('create_calendar_event', { calendarId: calUrl, title: `MCP-200 ${label}`, start: `${day}T01:00:00Z`, end: `${day}T02:00:00Z`, ...(reminders === undefined ? {} : { reminders }) });
      const id = r.items[0]?.match(/Event ID: (\S+?)\.(?:\s|$)/)?.[1];
      check(`${label}: created`, r.ok && !!id, r.ok ? '' : redact(r.items[0] ?? '').slice(0, 300));
      return id;
    };
    const record = async (label, id) => { console.log(`RECORD ${label}: stored ${JSON.stringify(facts(await stored(id)))}; tool reads ${JSON.stringify(await got(id))}`); };

    const s1 = await make('S1 reminders omitted'); await record('S1', s1);
    const s2 = await make('S2 reminders []', []); await record('S2', s2);
    const s3 = await make('S3 pop-up and email', [{ amount: 30, unit: 'minutes' }, { amount: 1, unit: 'days', action: 'email' }]); await record('S3', s3);
    show('S3 as stored', await stored(s3));

    const add = await call('update_calendar_event', { eventId: s3, reminders: [{ amount: 30, unit: 'minutes' }, { amount: 1, unit: 'days', action: 'email' }, { amount: 10, unit: 'minutes' }] });
    check('S3 add a third reminder, no flag: accepted', add.ok, redact(add.items[0] ?? '').slice(0, 300)); await record('S3 after add', s3);

    const before = await stored(s3);
    const same = await call('update_calendar_event', { eventId: s3, reminders: (await got(s3)).reminders });
    const after = await stored(s3);
    const alarmText = data => (data.match(/BEGIN:VALARM[\s\S]*END:VALARM/) ?? [''])[0];
    check('S3 list passed back unchanged: accepted', same.ok, redact(same.items[0] ?? '').slice(0, 300));
    check('S3 list passed back unchanged: the stored alarms are byte for byte the same', alarmText(before) === alarmText(after) && alarmText(after) !== '');

    const refusedCall = await call('update_calendar_event', { eventId: s3, reminders: [{ amount: 30, unit: 'minutes' }] });
    check('S3 dropping two reminders without replaceReminders: refused', !refusedCall.ok && /This would remove 2 reminders/.test(refusedCall.items[0] ?? ''), redact(refusedCall.items[0] ?? '').slice(0, 200));
    check('S3 after the refusal: stored bytes unchanged', (await stored(s3)) === after);
    const removal = await call('update_calendar_event', { eventId: s3, reminders: [{ amount: 30, unit: 'minutes' }], replaceReminders: true });
    let removedCount = -1; try { removedCount = JSON.parse(removal.items[1]).removedReminders.length; } catch { /* reported below */ }
    check('S3 with replaceReminders: accepted, and two removed reminders returned', removal.ok && removedCount === 2, `items ${removal.items.length}`); await record('S3 after removal', s3);

    const onDefault = await call('update_calendar_event', { eventId: s1, reminders: [...((await got(s1)).reminders ?? []), { amount: 5, unit: 'minutes' }] });
    check('S1 add to an event following the defaults: accepted', onDefault.ok, redact(onDefault.items[0] ?? '').slice(0, 300));
    console.log(`RECORD S1 response says the event left the defaults: ${/no longer follows its calendar's default reminders/.test(onDefault.items[0] ?? '')}`);
    await record('S1 after add', s1);

    // The values the web client stored for the same entries (docs/fastmail-action-availability.md).
    const triggers = data => alarmsOf(data).map(a => valueOf(a.find(l => propName(l) === 'TRIGGER') ?? ':?')).sort().join(' ');
    const s4 = await make('S4 units', [{ amount: 120, unit: 'minutes' }, { amount: 90, unit: 'minutes', when: 'after' }, { amount: 36, unit: 'hours' }, { amount: 14, unit: 'days' }, { amount: 0, unit: 'minutes' }, { amount: 48, unit: 'hours' }]);
    check('S4 timed units are stored as the web client stores them', triggers(await stored(s4)) === '-P2D -P2W -PT2H -PT36H PT0S PT1H30M', triggers(await stored(s4)));
    const s4Back = await call('update_calendar_event', { eventId: s4, reminders: (await got(s4)).reminders });
    check('S4 list passed back unchanged: accepted', s4Back.ok, redact(s4Back.items[0] ?? '').slice(0, 300));
    const allDay = async (label, reminders) => call('create_calendar_event', { calendarId: calUrl, title: `MCP-200 ${label}`, start: day, end: new Date(Date.parse(day) + 86400000).toISOString().slice(0, 10), reminders });
    const s5 = await allDay('S5 all-day', [{ daysBefore: 1, at: '09:00' }, { daysBefore: 0, at: '09:00' }, { daysBefore: 1, at: '00:00' }, { daysBefore: 7, at: '09:00' }]);
    const s5Id = s5.items[0]?.match(/Event ID: (\S+?)\.(?:\s|$)/)?.[1];
    check('S5 all-day reminders: created', s5.ok && !!s5Id, redact(s5.items[0] ?? '').slice(0, 300));
    check('S5 all-day reminders are stored as the web client stores them', triggers(await stored(s5Id)) === '-P1D -PT159H -PT15H PT9H', triggers(await stored(s5Id)));
    await record('S5', s5Id);
    const s5Back = await call('update_calendar_event', { eventId: s5Id, reminders: (await got(s5Id)).reminders });
    check('S5 list passed back unchanged: accepted', s5Back.ok, redact(s5Back.items[0] ?? '').slice(0, 300));
    const wrongForm = await allDay('S6 timed form on an all-day event', [{ amount: 1, unit: 'days' }]);
    check('S6 the timed form on an all-day event: refused, naming daysBefore', !wrongForm.ok && /daysBefore/.test(wrongForm.items[0] ?? ''), redact(wrongForm.items[0] ?? '').slice(0, 200));
    const oldShape = await call('update_calendar_event', { eventId: s4, reminders: [{ trigger: '-PT30M' }] });
    check('S4 a trigger entry: refused, naming amount and unit', !oldShape.ok && /amount/.test(oldShape.items[0] ?? ''), redact(oldShape.items[0] ?? '').slice(0, 200));
  } finally {
    client.close();
    const del = await dav('DELETE', calUrl);
    check('the collection was deleted', del.status >= 200 && del.status < 300, `HTTP ${del.status}`);
  }
}

async function minted() { return (await listCollections(await discoverHome())).filter(c => isMinted(c.url)); }
async function dump() {
  const targets = await minted();
  console.log(`minted collections: ${targets.length}`);
  for (const t of targets) for (const r of await fetchResources(t.url)) { report(redact(r.data.match(/^SUMMARY:(.*)$/m)?.[1]?.trim() ?? '(no SUMMARY)'), r.data); show('stored', r.data); }
}
async function cleanup() {
  for (const t of await minted()) { const del = await dav('DELETE', t.url); check('DELETE of a minted collection', del.status >= 200 && del.status < 300, `HTTP ${del.status}`); }
  check('no minted collection remains', (await minted()).length === 0);
}

try { await { survey, create, update, server, dump, cleanup }[MODE](); } catch (err) { check(`${MODE} completed without throwing`, false, redact(err?.message ?? String(err))); }
process.exit(failures() ? 1 : 0);
