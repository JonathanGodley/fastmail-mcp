// What this probe settles
// -----------------------
// What may be changed on this account's copy of an invitation someone else organised (#287):
// what the Fastmail web app writes when its Edit form (calendar, colour, "show as", reminders)
// is saved on one, and that the built server's update_calendar_event writes the same for the
// two of those it has parameters for while refusing everything else. Phases:
//
//   setup    Mints two collections and PUTs one event into the first: ORGANIZER and a second
//            guest at invented .invalid addresses, this account as a NEEDS-ACTION attendee,
//            starting about a day ahead. Leaves everything in place, so a person can open the
//            event in the web app, save one change, and run `dump`.
//   dump     READ-ONLY. Prints the event as stored, whichever minted collection holds it, and
//            each minted collection's colour property.
//   server   Through the BUILT server (run npm run build first), on the event `setup` made:
//            transparency alone, reminders alone and a reminder removal are accepted and
//            change nothing else stored; title alone, transparency with title, and reminders
//            with notify are refused with the stored bytes unchanged.
//   cleanup  Deletes every event in the minted collections with scheduling off, then the
//            collections.
//
// The copy is PUT by hand, not delivered by the server's scheduling, so it shows what an edit
// does to a stored received copy; a delivered invitation may differ in what it starts with
// (it may follow the calendar's default reminders, for one).
//
// Mail: the organiser's address cannot receive, so a reply the server tried to send would come
// back to this account as a delivery failure. Look for one after the web-app saves and after
// `server`. Never delete the event in the web app, which declines it; use `cleanup`.
//
// Run: python scripts/probes/run-probe.py calendar-received-copy.probe.mjs <setup|dump|server|cleanup>
// Output redacts the login, urls, calendar paths and every address outside .invalid; it prints test data and
// server-assigned ids, so quote from it only what CONTRIBUTING.md permits.
import { makeChecker, makeRedact } from './probelib.mjs';

const USERNAME = process.env.FASTMAIL_CALDAV_USERNAME, PASSWORD = process.env.FASTMAIL_CALDAV_PASSWORD;
if (!USERNAME || !PASSWORD) { console.error('FAIL  FASTMAIL_CALDAV_USERNAME / FASTMAIL_CALDAV_PASSWORD not set; run through run-probe.py'); process.exit(1); }
const MODE = process.argv[2];
if (!['setup', 'dump', 'server', 'cleanup'].includes(MODE)) { console.error('FAIL  first argument must be setup, dump, server or cleanup'); process.exit(1); }

const { check, failures } = makeChecker();
const ROOT = 'https://caldav.fastmail.com/dav/';
const AUTH = 'Basic ' + Buffer.from(`${USERNAME}:${PASSWORD}`).toString('base64');
const MINTED_PREFIX = 'mcp-287-';
const TITLE = 'MCP-287 received copy';
const NO_SCHEDULING = { 'Schedule-Reply': 'F', 'Scheduling-Enabled': 'F' };

const redact = makeRedact(USERNAME, { keepInvalid: true });
const isMinted = url => (new URL(url).pathname.split('/').filter(Boolean).at(-1) ?? '').startsWith(MINTED_PREFIX);

async function dav(method, url, { body, headers = {}, type = 'text/xml;charset=UTF-8' } = {}) {
  if (!['PROPFIND', 'REPORT', 'GET'].includes(method)) {
    // A write reaches only a collection this probe minted, and never from the read-only phase.
    if (MODE === 'dump' || !new URL(url).pathname.split('/').some(seg => seg.startsWith(MINTED_PREFIX))) throw new Error(`refusing ${method} outside a minted collection`);
  }
  const res = await fetch(url, { method, redirect: 'error', headers: { Authorization: AUTH, ...(body !== undefined ? { 'Content-Type': type } : {}), ...headers }, body });
  return { status: res.status, text: await res.text() };
}
const ok = r => r.status >= 200 && r.status < 300;
const el = (xml, name) => xml.match(new RegExp(`<(?:[\\w-]+:)?${name}(?:\\s[^>]*)?>([\\s\\S]*?)<\\/(?:[\\w-]+:)?${name}>`))?.[1];
const elAll = (xml, name) => [...xml.matchAll(new RegExp(`<(?:[\\w-]+:)?${name}(?:\\s[^>]*)?>([\\s\\S]*?)<\\/(?:[\\w-]+:)?${name}>`, 'g'))].map(m => m[1]);
const abs = href => new URL(href, ROOT).href;
const ENT = t => t.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#(\d+);/g, (_, n) => String.fromCharCode(+n)).replace(/&amp;/g, '&');
const unescapeXml = s => { let out = '', at = 0; for (const m of s.matchAll(/<!\[CDATA\[([\s\S]*?)\]\]>/g)) { out += ENT(s.slice(at, m.index)) + m[1]; at = m.index + m[0].length; } return out + ENT(s.slice(at)); };
const PROPFIND = props => `<?xml version="1.0" encoding="utf-8"?>\n<d:propfind xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav" xmlns:a="http://apple.com/ns/ical/"><d:prop>${props.map(p => `<${p}/>`).join('')}</d:prop></d:propfind>`;
const ALL_EVENTS = `<?xml version="1.0" encoding="utf-8"?>\n<c:calendar-query xmlns:c="urn:ietf:params:xml:ns:caldav" xmlns:d="DAV:"><d:prop><d:getetag/><c:calendar-data/></d:prop><c:filter><c:comp-filter name="VCALENDAR"><c:comp-filter name="VEVENT"/></c:comp-filter></c:filter></c:calendar-query>`;
const unfold = data => data.replace(/\r\n/g, '\n').replace(/\n[ \t]/g, '').split('\n').filter(Boolean);
const stamp = ms => new Date(ms).toISOString().slice(0, 19).replace(/[-:]/g, '') + 'Z';

async function principal() {
  const href = el(el((await dav('PROPFIND', ROOT, { body: PROPFIND(['d:current-user-principal']), headers: { Depth: '0' } })).text, 'current-user-principal') ?? '', 'href');
  if (!href) throw new Error('could not read current-user-principal');
  const props = (await dav('PROPFIND', abs(href.trim()), { body: PROPFIND(['c:calendar-home-set', 'c:calendar-user-address-set']), headers: { Depth: '0' } })).text;
  const home = el(el(props, 'calendar-home-set') ?? '', 'href');
  if (!home) throw new Error('could not read calendar-home-set');
  const me = elAll(el(props, 'calendar-user-address-set') ?? '', 'href').map(h => h.trim()).find(a => /^mailto:/i.test(a));
  if (!me) throw new Error('could not read a mailto calendar address');
  return { home: abs(home.trim()), me };
}
// The minted collections, oldest first, each with its colour and its events.
async function minted() {
  const { home } = await principal();
  const pf = await dav('PROPFIND', home, { body: PROPFIND(['d:resourcetype', 'a:calendar-color']), headers: { Depth: '1' } });
  const out = [];
  for (const block of elAll(pf.text, 'response')) {
    const href = (el(block, 'href') ?? '').trim();
    if (!href || !/calendar[\s/>]/.test(el(block, 'resourcetype') ?? '') || !isMinted(abs(href))) continue;
    const url = abs(href);
    const report = await dav('REPORT', url, { body: ALL_EVENTS, headers: { Depth: '1' } });
    const events = elAll(report.text, 'response').map(b => ({ url: abs((el(b, 'href') ?? '').trim()), data: unescapeXml(el(b, 'calendar-data') ?? '') })).filter(r => r.data);
    out.push({ url, colour: unescapeXml(el(block, 'calendar-color') ?? '') || '(none)', events });
  }
  return out.sort((a, b) => a.url.localeCompare(b.url));
}
const label = url => (new URL(url).pathname.split('/').filter(Boolean).at(-1) ?? '').replace(/-\d+$/, '');
const theEvent = collections => collections.flatMap(c => c.events.map(e => ({ ...e, collection: label(c.url) })));

async function setup() {
  if ((await minted()).length > 0) { check('no minted collection is left from an earlier run', false, 'run cleanup first'); return; }
  const { home, me } = await principal();
  const at = Date.now();
  const urls = ['a', 'b'].map(side => new URL(`${MINTED_PREFIX}${side}-${at}/`, home).href);
  for (const [i, url] of urls.entries()) {
    const mk = await dav('MKCALENDAR', url, { body: `<?xml version="1.0" encoding="utf-8"?>\n<c:mkcalendar xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav"><d:set><d:prop><d:displayname>MCP-287 probe ${i === 0 ? 'A' : 'B'}</d:displayname><c:supported-calendar-component-set><c:comp name="VEVENT"/></c:supported-calendar-component-set></d:prop></d:set></c:mkcalendar>` });
    check(`MKCALENDAR ${i === 0 ? 'A' : 'B'}`, ok(mk), `HTTP ${mk.status}`);
    if (!ok(mk)) return;
  }
  const start = Math.floor(at / 3600_000) * 3600_000 + 26 * 3600_000;
  const organiser = `mcp287-org-${at}@probe.invalid`;
  const ics = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//fastmail-mcp//received-copy-probe//EN', 'BEGIN:VEVENT',
    `UID:mcp287-${at}@probe.invalid`, `DTSTAMP:${stamp(at)}`, 'SEQUENCE:0', `DTSTART:${stamp(start)}`, `DTEND:${stamp(start + 3600_000)}`,
    `SUMMARY:${TITLE}`,
    `ORGANIZER;CN=Probe Organiser:mailto:${organiser}`,
    `ATTENDEE;CN=Probe Organiser;PARTSTAT=ACCEPTED;ROLE=CHAIR:mailto:${organiser}`,
    `ATTENDEE;CN=Probe Guest;PARTSTAT=NEEDS-ACTION;RSVP=TRUE;ROLE=REQ-PARTICIPANT:mailto:mcp287-guest-${at}@probe.invalid`,
    `ATTENDEE;PARTSTAT=NEEDS-ACTION;RSVP=TRUE;ROLE=REQ-PARTICIPANT:${me}`,
    'END:VEVENT', 'END:VCALENDAR'].join('\r\n') + '\r\n';
  const put = await dav('PUT', new URL(`mcp287-${at}.ics`, urls[0]).href, { body: ics, type: 'text/calendar; charset=utf-8', headers: { 'If-None-Match': '*' } });
  check('the received copy was stored in collection A', ok(put), `HTTP ${put.status}`);
}

async function dump() {
  const collections = await minted();
  for (const c of collections) console.log(`RECORD collection ${label(c.url)}: colour ${c.colour}, ${c.events.length} event(s)`);
  for (const e of theEvent(collections)) { console.log(`RECORD event in ${e.collection}:`); for (const line of unfold(e.data)) console.log('    ' + redact(line)); }
}

async function server() {
  const { fileURLToPath, pathToFileURL } = await import('node:url');
  const { join } = await import('node:path');
  const repo = fileURLToPath(new URL('../../', import.meta.url));
  const { createClient } = await import(pathToFileURL(join(repo, 'scripts', 'mcp-harness.mjs')).href);
  const found = theEvent(await minted());
  check('setup left exactly one event', found.length === 1, `${found.length} found`);
  if (found.length !== 1) return;
  const url = found[0].url;
  const stored = async () => (await dav('GET', url)).text;
  const lines = (data, names) => unfold(data).map(redact).filter(l => names.test(l));
  // LAST-MODIFIED is left out too: a copy stored without one gains it on the first accepted step.
  const others = data => unfold(data).filter(l => !/^(LAST-MODIFIED|TRANSP|BEGIN:VALARM|END:VALARM|UID:[0-9a-f-]{36}$|TRIGGER|ACTION|DESCRIPTION:Reminder|X-JMAP-USEDEFAULTALERTS)/i.test(l)).join('\n');
  const client = createClient({ env: process.env });
  try {
    await client.init();
    const call = async args => {
      try { const r = await client.call('update_calendar_event', { eventId: url, ...args }); return { ok: !r?.isError, text: (r?.content ?? []).map(c => c.text ?? '').join('\n') }; }
      catch (e) { return { ok: false, text: String(e?.message ?? e) }; }
    };
    const step = async (name, args, accepted) => {
      const before = await stored();
      const r = await call(args);
      const after = await stored();
      check(`${name}: ${accepted ? 'accepted' : 'refused'}`, r.ok === accepted, redact(r.text).slice(0, 300));
      if (accepted) {
        check(`${name}: nothing else stored changed`, others(before) === others(after));
        const value = n => unfold(after).find(l => l.startsWith(`${n}:`))?.slice(n.length + 1);
        const had = unfold(before).find(l => l.startsWith('LAST-MODIFIED:'))?.slice(14);
        check(`${name}: LAST-MODIFIED is ${had ? 'as it was' : 'now DTSTAMP\'s value'}`, value('LAST-MODIFIED') === (had ?? value('DTSTAMP')));
      }
      else check(`${name}: stored bytes unchanged`, before === after);
      // This account's own line: every other guest is at .invalid, which stays, and this address need not be the login.
      console.log(`RECORD ${name}: ${JSON.stringify(lines(after, /^(TRANSP|TRIGGER|ACTION|SEQUENCE|DTSTAMP|LAST-MODIFIED|ATTENDEE.*<(account|email)>)/i))}`);
      if (accepted) console.log(`RECORD ${name}: response mentions mail or scheduling: ${/mail|notif|schedul/i.test(r.text)}`);
    };
    await step('transparency free', { transparency: 'free' }, true);
    await step('transparency busy', { transparency: 'busy' }, true);
    await step('a pop-up reminder added', { reminders: [{ amount: 45, unit: 'minutes' }] }, true);
    await step('the reminder removed', { reminders: [], replaceReminders: true }, true);
    await step('title alone', { title: 'MCP-287 renamed' }, false);
    await step('transparency with title', { transparency: 'free', title: 'MCP-287 renamed' }, false);
    await step('reminders with notify', { reminders: [{ amount: 45, unit: 'minutes' }], notify: false }, false);
  } finally {
    client.close();
  }
}

async function cleanup() {
  for (const c of await minted()) {
    for (const e of c.events) { const del = await dav('DELETE', e.url, { headers: NO_SCHEDULING }); check('DELETE of an event, scheduling off', ok(del), `HTTP ${del.status}`); }
    const del = await dav('DELETE', c.url);
    check('DELETE of a minted collection', ok(del), `HTTP ${del.status}`);
  }
  check('no minted collection remains', (await minted()).length === 0);
}

try { await { setup, dump, server, cleanup }[MODE](); } catch (err) { check(`${MODE} completed without throwing`, false, redact(err?.message ?? String(err))); }
process.exit(failures() ? 1 : 0);
