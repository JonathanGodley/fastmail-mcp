// Does changing our own PARTSTAT on an invitation over CalDAV make Fastmail send the organiser
// an iTIP reply (#198)? The cleanup also shows what deleting the calendar holding a received
// invitation sends (#271); a single-event delete, the path delete_calendar_event takes, is not run.
//
// Fixture: one event in a temporary MKCALENDAR collection (no fallback to a real calendar),
// organised by an address at the reserved .invalid TLD, with the account's own calendar-user
// address as a NEEDS-ACTION attendee. The probe PUTs PARTSTAT=ACCEPTED and reads back
// SCHEDULE-STATUS on ORGANIZER (RFC 6638 3.2.9); the collection is deleted in finally.
//
// SENDS MAIL: each reply really is sent. The .invalid organiser cannot receive it, so each one
// comes back to the account as an "Undelivered Mail Returned to Sender" bounce (two per run:
// the acceptance, and the decline the collection delete sends). Nothing sweeps them; the
// attached original carries the METHOD and PARTSTAT, which is the second line of evidence.
//
// Output masks every mailto: address. Run: python scripts/probes/run-probe.py calendar-rsvp-reply.probe.mjs
import { makeChecker } from './probelib.mjs';

const USERNAME = process.env.FASTMAIL_CALDAV_USERNAME, PASSWORD = process.env.FASTMAIL_CALDAV_PASSWORD;
if (!USERNAME || !PASSWORD) { console.error('FASTMAIL_CALDAV_USERNAME / FASTMAIL_CALDAV_PASSWORD not set; run through run-probe.py'); process.exit(1); }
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
const mask = l => l.replace(/mailto:[^;:\s]+/gi, 'mailto:<addr>');

const root = await dav('PROPFIND', ROOT, { body: PF(['d:current-user-principal']), headers: { Depth: '0' } });
const principal = abs(el(el(root.text, 'current-user-principal'), 'href').trim());
const pp = await dav('PROPFIND', principal, { body: PF(['c:calendar-home-set', 'c:calendar-user-address-set']), headers: { Depth: '0' } });
const home = abs(el(el(pp.text, 'calendar-home-set'), 'href').trim());
const me = [...(el(pp.text, 'calendar-user-address-set') ?? '').matchAll(/<(?:[\w-]+:)?href>([^<]+)</g)].map(m => m[1].trim()).find(a => /^mailto:/i.test(a));
if (!me) { console.error('the principal lists no mailto: calendar-user address'); process.exit(1); }

const STAMP = Date.now();
const cal = new URL(`zz-rsvp-probe-${STAMP}/`, home).href;
const uid = `zz-rsvp-probe-${STAMP}@probe.invalid`;
const href = new URL(`${uid}.ics`, cal).href;
const dtstamp = new Date().toISOString().slice(0, 19).replace(/[-:]/g, '') + 'Z';
const ev = partstat => ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//fastmail-mcp//rsvp-probe//EN',
  'BEGIN:VEVENT', `UID:${uid}`, `DTSTAMP:${dtstamp}`, 'SEQUENCE:0',
  'DTSTART:20270707T000000Z', 'DTEND:20270707T010000Z', 'SUMMARY:zz rsvp probe',
  'ORGANIZER;CN=Probe Organiser:mailto:organiser@probe.invalid',
  'ATTENDEE;CN=Probe Organiser;PARTSTAT=ACCEPTED;ROLE=CHAIR:mailto:organiser@probe.invalid',
  `ATTENDEE;PARTSTAT=${partstat};RSVP=TRUE;ROLE=REQ-PARTICIPANT:${me}`,
  'END:VEVENT', 'END:VCALENDAR'].join('\r\n') + '\r\n';
const organizer = ics => unfold(ics).find(l => l.startsWith('ORGANIZER')) ?? '';

let made = false;
try {
  const mk = await dav('MKCALENDAR', cal, { body: `<c:mkcalendar xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav"><d:set><d:prop><d:displayname>zz rsvp probe</d:displayname><c:supported-calendar-component-set><c:comp name="VEVENT"/></c:supported-calendar-component-set></d:prop></d:set></c:mkcalendar>` });
  check('MKCALENDAR accepted (never falls back to a real calendar)', mk.status === 201, `HTTP ${mk.status}`);
  if (mk.status !== 201) throw new Error('no temporary calendar');
  made = true;
  const p1 = await dav('PUT', href, { body: ev('NEEDS-ACTION'), headers: { 'Content-Type': 'text/calendar; charset=utf-8', 'If-None-Match': '*' } });
  check('attendee copy created', p1.status === 201, `HTTP ${p1.status}`);
  if (p1.status !== 201) throw new Error('no attendee copy to change');
  const g1 = await dav('GET', href);
  check('no SCHEDULE-STATUS on ORGANIZER after create', !/SCHEDULE-STATUS=/.test(organizer(g1.text)), mask(organizer(g1.text)));
  const etag = g1.headers.get('etag');
  const p2 = await dav('PUT', href, { body: ev('ACCEPTED'), headers: { 'Content-Type': 'text/calendar; charset=utf-8', ...(etag ? { 'If-Match': etag } : {}) } });
  check('PARTSTAT=ACCEPTED PUT accepted', p2.status === 204 || p2.status === 201, `HTTP ${p2.status}`);
  const g2 = await dav('GET', href);
  const st = organizer(g2.text).match(/SCHEDULE-STATUS=([\d.]+)/)?.[1];
  check('SCHEDULE-STATUS set on ORGANIZER after the change (a reply was scheduled)', !!st, `status ${st ?? 'none'}`);
} finally {
  if (made) {
    const d = await dav('DELETE', cal);
    check('temporary calendar deleted (this sends the organiser a decline)', d.status === 204 || d.status === 200, `HTTP ${d.status}`);
  }
}
process.exit(failures() ? 1 : 0);
