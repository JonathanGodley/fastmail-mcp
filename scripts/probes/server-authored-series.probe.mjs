// What this probe settles
// -----------------------
// Whether a repeating event THIS server's create_calendar_event writes (#146) is stored by
// Fastmail as sent, expanded by Fastmail's server to the occurrences asked for, and shown by the
// Fastmail web app as its own series would be; and what a later write to a stored series does and
// mails. How the web app shows one is a person looking at a screen, so `create` and `cleanup` are
// two phases with that person in between, as in `server-authored-events.probe.mjs`.
//
// What each phase does, needs and prints is in this probe's row of README.md, and what it mails or
// leaves behind under "Safety rules" there: READ BOTH BEFORE A RUN. What some of them decide:
//
//   raw4    Whether a switch between all-day and timed can return a series to the calendar's default
//           reminders; whether "this and all future" can carry an occurrence with its own reminder
//           into the new series; what a start moved past the rule's end leaves.
//   raw5    Whether this server compares starts as Fastmail's does, where two occurrences share one;
//           which edited occurrences survive a start moved past the rule's end.
//   split   Whether the server rewrites a property the tool compares, which would make the tool undo
//           every change of one occurrence and every later one.
//   delete1 Whether the server applies an exclusion with no zone.
//   raw8    Whether an edited occurrence, or a series' own block, taken off the default reminders can be
//           written with no flag line, as the web app leaves one, or needs the flag FALSE; and whether
//           one can keep the calendar's default alarm beside its own.
//   raw9    Whether a reminder's lines come back unchanged from the store and from the expansion.
//   guests2 Whether the invitation mailed differs for a guest stored with the web app's parameters, and
//           whether a guest stored with them and SCHEDULE-AGENT=NONE is mailed one.
//   answers Whether the server itself resets a guest's stored answer when the organiser's write moves or
//           renames the event (#329).
//   reset   Whether a guest's answer the organiser's write takes back to "not answered", with the start
//           moved, is stored as sent (#329).
//   utc     Nothing by itself: leaves two events stored in UTC, which the web app cannot make, for a
//           person to edit there (#328).
//   seed328 Nothing by itself: leaves nine records, most of them shapes the web app cannot make, for a
//           person to switch to floating time there (#328).
//   seed328b Nothing by itself: leaves two more, an edited occurrence whose RECURRENCE-ID has no zone, in a zoned
//           series, and one with a clock in an all-day series (#328, #343).
//   seed328c Nothing by itself: leaves four more, whose edited occurrences start in a zone defined only in the
//           record, in UTC, in another zone at the series' clock, and at the later clock of a skipped hour (#328, #348).
//   seed328d Nothing by itself: leaves two more, whose edited occurrence has both its start and its RECURRENCE-ID at
//           the later clock of a skipped hour (#348).
//   seed328e Nothing by itself: leaves one more, whose edited occurrence is named by the later clock of a skipped hour
//           and starts at the same clock in another zone (#348).
//   seed328f Nothing by itself: leaves one more, a series whose rule is outside the web app's menu, with an edited
//           occurrence that starts in UTC at the clock a later occurrence of the series has (#328).
//   seed343 Nothing by itself: leaves two more, each a series in Sydney's zone whose edited occurrence has a
//           RECURRENCE-ID with no zone (#343).
//   seed343b Nothing by itself: leaves five more of that shape, one for each change to make in the web app: a delete
//           of that occurrence, all of them, one and every later one, a spare, and one with a guest (#343).
//   float328 Whether update_calendar_event with `timeZone: "floating"` and no times stores what the web app does
//           (#328): on an event, a series, one occurrence, and one occurrence and every later one.
//   read    What this server's list_calendar_events and get_calendar_event give for a record the web app
//           left, above all an occurrence stored on a floating clock in a series stored in a time zone.
//           For one, Fastmail's expansion gave two blocks under one RECURRENCE-ID, the replaced occurrence
//           and the floating one (measured 2026-12-29). What the two tools gave for one is in README.md.
//           The lookup behind get_calendar_event asks every calendar in the account, not only this one.
//           Every edited occurrence stored with a start in the window must have one row, at that start.
//   retitle Whether update_calendar_event's change of one occurrence stored on a floating clock, in a series
//           stored in a time zone (#337), or in a time zone in a series on a floating clock, or named with no zone
//           in a series stored in one (#343), is stored
//           by the real server and reads back. It puts the title back but not the whole record: both writes can
//           raise the event's revision number and its stamps, which stay raised, and no check looks at them. A
//           RECURRENCE-ID with no zone, in a series that has one, is left in the series' zone, so run `read` before it.
//
// Usage (via the token launcher; `npm run build` first, since no phase checks that this checkout's
// `dist/index.js` is newer than its `src/`):
//
//   python scripts/probes/run-probe.py server-authored-series.probe.mjs <phase> [calendarName]
//
//   create, then the operator opens the Fastmail web app and looks at the nine series, and for `app`
//   makes "MCP-146 app weekly" (timed, on the calendar's default reminders) and "MCP-146 app daily"
//   (five times, the first occurrence then deleted with "This event only") in the same calendar;
//   tool, app and raw, in that order; raw2 to raw9, split, delete1, invite and invite3, in any;
//   raw6 <calendarName> watch
//   guests i-know-this-sends-mail [calendarName], and the same for guests2, answers and received
//   reset i-know-this-sends-mail, which needs no calendar: it makes its own and deletes it
//   utc i-know-this-sends-mail <calendarName>, which has no default, and the same for seed343b
//   seed328 <calendarName>, which has no default either, and the same for seed328b, seed328c, seed328d, seed328e, seed328f, seed343 and float328
//   guests2 i-know-this-sends-mail <calendarName> swap, which exchanges how its two guests are stored
//   dump <calendarName> <fromISO> <toISO>
//   read <from> <to> <calendarName>, two dates (YYYY-MM-DD), both included, and a name with no default
//   retitle i-know-this-sends-mail <YYYY-MM-DD> <calendarName> [title], a name with no default either, and the
//           exact title of the occurrence, for a day that has more than one it could take
//   cleanup
//   mail <sinceISO> [titlePrefix], which needs neither the calendar nor a build
//
// `calendarName` defaults to "MCP series probe calendar" and must be the SAME in every phase.
// `sinceISO` ends in Z or an offset (2026-12-25T22:15:00+11:00); `titlePrefix` defaults to "mcp-146 ",
// and one that does not start with "mcp-146" is refused: it is all that parts test events from real
// mail. A bounce can lag, so a message missing from a `mail` run is not proof that none went.
//
// THE FIXTURES PERSIST until `cleanup`. Three never end (five with the invitations), so an un-run
// `cleanup` leaves a calendar that repeats for good. Only the reminders series can alert anyone, by
// pop-up: the other eight are made with an empty reminder list, since one left out makes an event
// follow the calendar's default reminders, as the two made by hand do.
//
// NEVER TOUCH A COLLECTION IT DID NOT MINT. `cleanup` deletes collections, and a display name
// cannot identify one: a target must carry the name AND sit directly in this account's calendar
// home, under a last path segment starting with `mcp-146-`, which only `create` mints. `create`
// mints a fresh collection on every run, with no fallback, and addresses its writes by that URL.
// Anything else is refused, non-zero.
//
// `guests`, `guests2`, `answers`, `reset` AND `received` SEND MAIL ON PURPOSE, AND `utc`, `seed343b` AND `retitle` CAN, to invented addresses or, for `guests2`, to
// the one or two that PROBE_GUEST_ADDRESSES gives, which its operator must own. In code, before any
// request that could mail, every person it writes, and every one on the record a tool is about to
// change, is at `.invalid`, is one of those, or is this account (the organiser, but never for
// `received`), or the phase ends there. Every other PUT and delete of theirs turns scheduling off, so
// only the call under test, or the PUTs of `guests2`, `answers`, `reset` and `utc`, can mail. `answers` makes 14, each of
// an event with two guests: 7 invitations and 7 changes, so up to 28 messages. By Cyrus's source, a change
// of `SEQUENCE` alone mails nobody, which leaves 26. `reset` makes 4, each of an event with one guest: up
// to 4 messages. `utc` makes 2, each of an event with two guests: up to 4 messages. By Cyrus's
// source an event more than a week past its end is by default not mailed about; both ended in 2012, so if
// Fastmail keeps that default, none. Not measured. `retitle` makes 2 calls about one occurrence: up to 2
// messages to each of its guests, and none where the tool finds that the occurrence has ended. `seed343b` writes with
// scheduling off, so only a change its operator then makes to the event with a guest can mail.
//
// EVERY OTHER PHASE IS EXPECTED TO SEND NONE; NOT MEASURED FOR A REPEATING INVITATION. Of them only
// `invite` and `invite3` write participants, always with an organiser at `.invalid`, never this
// account, and `raw9` an email reminder to `.invalid`, dated years ahead:
//  - The PUT of a single received invitation mailed nobody: README row of
//    `calendar-schedule-agent.probe.mjs`, case A2, created with no scheduling header and deleted
//    with `Schedule-Reply: F`. Both phases send `Scheduling-Enabled: F` as well, which Cyrus's
//    source reads as no scheduling at all for the request.
//  - `cleanup` DELETEs each event with both headers, then the collection only once it reads as
//    empty: deleting a collection that still holds an invitation declines it by mail (#271).
//
// NOTHING PRINTED IDENTIFIES THE ACCOUNT. The account name, every email-shaped string, and every URL
// and href are redacted, but for addresses at `.invalid` in `guests2`, `raw9`, `dump` and `mail`, and the
// invented uri of the audio reminder in `raw9`. `mail` never prints an id, a mailbox, a subject line, a
// name, any other address or body text. `dump` prints all else a person typed into its records, and
// their UIDs.

import { makeChecker, makeRedact, mintedPath, text, jsonOf } from './probelib.mjs';
import { createClient } from '../mcp-harness.mjs';

const SCRIPT = 'python scripts/probes/run-probe.py server-authored-series.probe.mjs';
const USERNAME = process.env.FASTMAIL_CALDAV_USERNAME;
const PASSWORD = process.env.FASTMAIL_CALDAV_PASSWORD;
const MODES = ['create', 'tool', 'app', 'raw', 'raw2', 'raw3', 'raw4', 'raw5', 'raw6', 'raw7', 'raw8', 'raw9', 'split', 'delete1', 'guests', 'guests2', 'answers', 'reset', 'utc', 'seed328', 'seed328b', 'seed328c', 'seed328d', 'seed328e', 'seed328f', 'seed343', 'seed343b', 'float328', 'invite', 'invite3', 'received', 'dump', 'read', 'retitle', 'cleanup', 'mail'];
const MAILING_MODES = ['guests', 'guests2', 'answers', 'reset', 'utc', 'seed343b', 'received', 'retitle'];
const MAIL_CONFIRMATION = 'i-know-this-sends-mail';
const RETITLE_SUFFIX = ' (retitle probe)';

if (!USERNAME || !PASSWORD) {
  console.error('FAIL  FASTMAIL_CALDAV_USERNAME / FASTMAIL_CALDAV_PASSWORD not set.');
  console.error(`      Run through: ${SCRIPT} <${MODES.join('|')}>`);
  process.exit(1);
}

const MODE = process.argv[2];
if (!MODES.includes(MODE)) {
  console.error(`FAIL  first argument must be one of ${MODES.join(', ')}.`);
  console.error(`      ${SCRIPT} <phase> [calendarName]`);
  console.error(`      ${SCRIPT} <${MAILING_MODES.filter(mode => !['reset', 'utc', 'seed343b', 'retitle'].includes(mode)).join('|')}> ${MAIL_CONFIRMATION} [calendarName]`);
  console.error(`      ${SCRIPT} reset ${MAIL_CONFIRMATION}`);
  console.error(`      ${SCRIPT} <utc|seed343b> ${MAIL_CONFIRMATION} <calendarName>`);
  console.error(`      ${SCRIPT} retitle ${MAIL_CONFIRMATION} <YYYY-MM-DD> <calendarName> [title]`);
  console.error(`      ${SCRIPT} guests2 ${MAIL_CONFIRMATION} <calendarName> swap`);
  console.error(`      ${SCRIPT} <seed328|seed328b|seed328c|seed328d|seed328e|seed328f|seed343|float328> <calendarName>`);
  console.error(`      ${SCRIPT} dump <calendarName> <fromISO> <toISO>`);
  console.error(`      ${SCRIPT} read <from> <to> <calendarName>`);
  console.error(`      ${SCRIPT} mail <sinceISO> [titlePrefix]`);
  process.exit(1);
}
const [DUMP_FROM, DUMP_TO] = process.argv.slice(4, 6).map(given => (/^\d{4}-\d\d-\d\d(T.*(Z|[+-]\d\d:\d\d))?$/i.test(given) ? Date.parse(given) : Number.NaN));
const isWindow = DUMP_FROM < DUMP_TO;
if (MODE === 'dump' && !isWindow) {
  console.error('FAIL  dump needs a window: two dates, or times ending in Z or an offset, the first the earlier. Nothing was requested.');
  console.error(`      ${SCRIPT} dump "MCP series probe calendar" 2027-01-01 2027-03-01`);
  process.exit(1);
}
const [READ_FROM, READ_TO, READ_NAME] = process.argv.slice(3, 6);
// Through a Date and back, so that a day the month does not have is refused.
const isDay = given => /^\d{4}-\d\d-\d\d$/.test(given) && !Number.isNaN(Date.parse(given)) && new Date(given).toISOString().startsWith(given);
if (MODE === 'read' && !(isDay(READ_FROM) && isDay(READ_TO) && READ_FROM <= READ_TO && READ_NAME)) {
  console.error('FAIL  read needs two dates (YYYY-MM-DD), the first no later than the second, then the name of a calendar this probe made. Nothing was requested. To run it:');
  console.error(`      ${SCRIPT} read <from> <to> <calendarName>`);
  process.exit(1);
}
const SENDS_MAIL = MAILING_MODES.includes(MODE);
if (SENDS_MAIL && process.argv[3] !== MAIL_CONFIRMATION) {
  console.error(`FAIL  ${MODE} sends real mail from this account, which bounces back to it. Nothing was requested. To run it:`);
  console.error(`      ${SCRIPT} ${MODE} ${MAIL_CONFIRMATION}${{ reset: '', utc: ' <calendarName>', seed343b: ' <calendarName>', retitle: ' <YYYY-MM-DD> <calendarName> [title]' }[MODE] ?? ' [calendarName]'}`);
  if (MODE === 'retitle') {
    console.error(`      It would add ${JSON.stringify(RETITLE_SUFFIX)} to the title of the one occurrence that day on floating time in a series that is not,`);
    console.error('      in a time zone in one that is, or named with no zone in one that has one, read it back, then put the title back and read it again: two update_calendar_event calls, each of which can mail that occurrence\'s guests.');
    console.error('      Run `npm run build` first: whether the build is newer than src/ is not checked.');
  }
  process.exit(1);
}
const [RETITLE_DAY, RETITLE_NAME, RETITLE_TITLE] = process.argv.slice(4, 7);
if (MODE === 'retitle' && !(isDay(RETITLE_DAY) && RETITLE_NAME)) {
  console.error('FAIL  retitle needs a date (YYYY-MM-DD), then the name of a calendar this probe made. Nothing was requested. To run it:');
  console.error(`      ${SCRIPT} retitle ${MAIL_CONFIRMATION} <YYYY-MM-DD> <calendarName> [title]`);
  process.exit(1);
}
if (['utc', 'seed343b'].includes(MODE) && !process.argv[4]) {
  console.error(`FAIL  ${MODE} needs the name of a calendar this probe made, since it leaves its records there. Nothing was requested. To run it:`);
  console.error(`      ${SCRIPT} ${MODE} ${MAIL_CONFIRMATION} <calendarName>`);
  process.exit(1);
}
if (['seed328', 'seed328b', 'seed328c', 'seed328d', 'seed328e', 'seed328f', 'seed343', 'float328'].includes(MODE) && !process.argv[3]) {
  console.error(`FAIL  ${MODE} needs the name of a calendar this probe made, since it leaves its records there. Nothing was requested. To run it:`);
  console.error(`      ${SCRIPT} ${MODE} <calendarName>`);
  process.exit(1);
}
// Real addresses the operator owns, which `guests2` invites in place of invented ones and `mail` labels.
const READS_GUESTS = MODE === 'guests2' || MODE === 'mail';
const GIVEN_GUESTS = READS_GUESTS ? (process.env.PROBE_GUEST_ADDRESSES ?? '').toLowerCase().split(',').map(given => given.trim()).filter(Boolean) : [];
const IS_SWAPPED = process.argv[5] === 'swap';
if (READS_GUESTS && (GIVEN_GUESTS.length > 2 || GIVEN_GUESTS.includes(USERNAME.toLowerCase()) || new Set(GIVEN_GUESTS).size !== GIVEN_GUESTS.length ||
  !GIVEN_GUESTS.every(given => /^[a-z0-9._+-]+@([a-z0-9-]+\.)+[a-z]{2,}$/.test(given)) ||
  (MODE === 'guests2' && process.argv[5] !== undefined && !IS_SWAPPED))) {
  console.error('FAIL  PROBE_GUEST_ADDRESSES takes one or two different addresses with a comma between, neither of them this account\'s login, and the only word `guests2` takes after the calendar name is `swap`. Nothing was requested.');
  process.exit(1);
}
const CAL_NAME = ({ read: READ_NAME, retitle: RETITLE_NAME }[MODE] ?? process.argv[SENDS_MAIL ? 4 : 3]) || 'MCP series probe calendar';
const printCleanupCommand = (print = console.log) => {
  print(`  ${SCRIPT} cleanup ${JSON.stringify(CAL_NAME)}`);
  print('  Once `invite` has run, use only a version of this probe that has that phase: the `cleanup` of an');
  print('  older checkout deletes the calendar whole, which mails the invitations\' organiser.');
};

const ROOT = 'https://caldav.fastmail.com/dav/';
const MINTED_PREFIX = 'mcp-146-';
const { mintedSegment, isMintedUnder } = mintedPath(MINTED_PREFIX);
// Set by discoverHome; until then nothing counts as minted, so no write can be made.
let calendarHome;
const isMinted = url => calendarHome !== undefined && isMintedUnder(url, ROOT, calendarHome);

const AUTH = 'Basic ' + Buffer.from(`${USERNAME}:${PASSWORD}`).toString('base64');

const redact = makeRedact(USERNAME);

const { check: printCheck, failures } = makeChecker();
let checksMade = 0;
const check = (...given) => {
  checksMade++;
  printCheck(...given);
};

// --- raw CalDAV ---------------------------------------------------------------------------

async function dav(method, url, { body, headers = {} } = {}) {
  const res = await fetch(url, {
    method,
    // A redirected write would land on a URL the path test never saw.
    redirect: method === 'PROPFIND' || method === 'REPORT' ? 'follow' : 'manual',
    headers: {
      Authorization: AUTH,
      ...(body !== undefined ? { 'Content-Type': 'text/xml;charset=UTF-8' } : {}),
      ...headers,
    },
    body,
  });
  return { status: res.status, statusText: res.statusText, etag: res.headers.get('etag'), text: await res.text() };
}

const succeeded = res => res.status >= 200 && res.status < 300;
const outcomeOf = res => `HTTP ${res.status} ${res.statusText}` +
  (res.status >= 300 && res.status < 400 ? ', a redirect, which this probe never follows on a write' : '');

/** A PROPFIND or REPORT, which must answer 207: any other answer would read as "nothing there". */
async function davRead(method, url, body, depth) {
  const res = await dav(method, url, { body, headers: { Depth: depth } });
  if (res.status !== 207) throw new Error(`${method} ${url} answered HTTP ${res.status} ${res.statusText}, not 207`);
  return res.text;
}

// Every XML matcher tolerates any namespace prefix because Cyrus picks its own.
const elAll = (xml, name) =>
  [...xml.matchAll(new RegExp(`<(?:[\\w-]+:)?${name}(?:\\s[^>]*)?>([\\s\\S]*?)<\\/(?:[\\w-]+:)?${name}>`, 'g'))].map(m => m[1]);
const el = (xml, name) => elAll(xml, name)[0];
const abs = href => new URL(href, ROOT).href;

// calendar-data can arrive as CDATA, not entity-escaped, with escaped text either side of it.
const ENTITIES = t => t
  .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"')
  .replace(/&#(\d+);/g, (_, n) => String.fromCharCode(+n))
  .replace(/&#x([0-9a-f]+);/gi, (_, n) => String.fromCharCode(parseInt(n, 16)))
  .replace(/&amp;/g, '&');
const unescapeXml = s => {
  let out = '';
  let at = 0;
  for (const m of s.matchAll(/<!\[CDATA\[([\s\S]*?)\]\]>/g)) {
    out += ENTITIES(s.slice(at, m.index)) + m[1];
    at = m.index + m[0].length;
  }
  return out + ENTITIES(s.slice(at));
};
const escapeXml = s => String(s)
  .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');

const PROPFIND = props =>
  `<?xml version="1.0" encoding="utf-8"?>\n<d:propfind xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav">` +
  `<d:prop>${props.map(p => `<${p}/>`).join('')}</d:prop></d:propfind>`;

/** Every event in the collection as stored, or, given a window, expanded over it: the request
 *  src/caldav-dav-answers.ts sends through its CalDAV library. */
function calendarQuery(window) {
  const range = window && `start="${utcStamp(window.startMs)}" end="${utcStamp(window.endMs)}"`;
  return `<?xml version="1.0" encoding="utf-8"?>\n` +
    `<c:calendar-query xmlns:c="urn:ietf:params:xml:ns:caldav" xmlns:d="DAV:"><d:prop><d:getetag/>` +
    (range ? `<c:calendar-data><c:expand ${range}/></c:calendar-data>` : '<c:calendar-data/>') +
    `</d:prop><c:filter><c:comp-filter name="VCALENDAR"><c:comp-filter name="VEVENT">` +
    (range ? `<c:time-range ${range}/>` : '') +
    `</c:comp-filter></c:comp-filter></c:filter></c:calendar-query>`;
}

async function principalProperty(name) {
  const root = await davRead('PROPFIND', ROOT, PROPFIND(['d:current-user-principal']), '0');
  const principal = el(el(root, 'current-user-principal') ?? '', 'href');
  if (!principal) throw new Error('could not read current-user-principal');
  return el(await davRead('PROPFIND', abs(principal.trim()), PROPFIND([`c:${name}`]), '0'), name) ?? '';
}

async function discoverHome() {
  const home = el(await principalProperty('calendar-home-set'), 'href');
  if (!home) throw new Error('could not read calendar-home-set');
  calendarHome = abs(home.trim());
  return calendarHome;
}

/** The addresses this account organises events in one calendar as: the calendar's own list, else the principal's. */
async function calendarAddresses(calendarUrl) {
  const property = 'calendar-user-address-set';
  const mailtos = xml => elAll(xml, 'href').map(href => /^mailto:(.+)$/i.exec(unescapeXml(href).trim())?.[1]).filter(Boolean);
  const own = mailtos(el(await davRead('PROPFIND', calendarUrl, PROPFIND([`c:${property}`]), '0'), property) ?? '');
  return own.length ? own : mailtos(await principalProperty(property));
}

/** This account's own calendar address, as a mailto: URI. */
async function ownAddress() {
  const address = elAll(await principalProperty('calendar-user-address-set'), 'href')
    .map(href => unescapeXml(href).trim()).find(href => /^mailto:/i.test(href));
  if (!address) throw new Error('the principal lists no mailto: calendar address');
  return address;
}

/** The calendar collections under the home that carry CAL_NAME, split by who made them. */
async function collectionsNamed(homeUrl) {
  const xml = await davRead('PROPFIND', homeUrl, PROPFIND(['d:displayname', 'd:resourcetype']), '1');
  const named = [];
  for (const block of elAll(xml, 'response')) {
    const href = (el(block, 'href') ?? '').trim();
    if (!href || abs(href) === homeUrl) continue;
    if (!/calendar[\s/>]/.test(el(block, 'resourcetype') ?? '')) continue;
    if (unescapeXml(el(block, 'displayname') ?? '') === CAL_NAME) named.push(abs(href));
  }
  return { minted: named.filter(isMinted), foreign: named.filter(url => !isMinted(url)) };
}

async function fetchResources(calendarUrl, window) {
  const out = [];
  for (const block of elAll(await davRead('REPORT', calendarUrl, calendarQuery(window), '1'), 'response')) {
    const data = unescapeXml(el(block, 'calendar-data') ?? '');
    if (data) out.push({ href: (el(block, 'href') ?? '').trim(), data: data.replace(/\r\n/g, '\n').trim() });
  }
  return out;
}

/** The unfolded lines of each VEVENT, without those of a reminder inside it. */
function eventBlocks(data) {
  const lines = data.replace(/\n[ \t]/g, '');
  return [...lines.matchAll(/^BEGIN:VEVENT$([\s\S]*?)^END:VEVENT$/gm)]
    .map(m => m[1].replace(/^BEGIN:VALARM$[\s\S]*?^END:VALARM$/gm, '').split('\n').filter(Boolean));
}
const linesNamed = (block, name) => block.filter(line => line.startsWith(`${name}:`) || line.startsWith(`${name};`));
const summaryOf = data => linesNamed(eventBlocks(data)[0] ?? [], 'SUMMARY')[0]?.slice('SUMMARY:'.length) ?? '(no SUMMARY)';

// --- dates, fixtures and what each should give ---------------------------------------------
// Dates are YYYY-MM-DD strings and clocks YYYY-MM-DDTHH:MM:SS, counted in UTC so that the host's
// own zone never enters. Nothing here comes from src/: the expected values are worked out apart
// from the code under test.

const DAY = 24 * 60 * 60 * 1000;
const [SUNDAY, MONDAY, TUESDAY, WEDNESDAY, THURSDAY] = [0, 1, 2, 3, 4];
const MIN_DAYS_AHEAD = 2;

const dateMs = date => Date.parse(`${date}T00:00:00Z`);
const msDate = ms => new Date(ms).toISOString().slice(0, 10);
const utcStamp = ms => new Date(ms).toISOString().replace(/[-:]|\.\d+/g, '');
const addDays = (date, n) => msDate(dateMs(date) + n * DAY);
const weekdayOf = date => new Date(dateMs(date)).getUTCDay();
const dayOfMonth = date => Number(date.slice(8));
/** Only for a day of the month that every month has. */
const addMonths = (date, n) => {
  const [y, m, d] = date.split('-').map(Number);
  return msDate(Date.UTC(y, m - 1 + n, d));
};
/** The second Tuesday of the month `n` months after `date`'s. */
const secondTuesday = (date, n = 0) => {
  const first = addMonths(`${date.slice(0, 7)}-01`, n);
  return addDays(first, (TUESDAY - weekdayOf(first) + 7) % 7 + 7);
};
const every = (days, date, count) => Array.from({ length: count }, (_, i) => addDays(date, i * days));

/** The clock an instant shows in a zone. */
const clockIn = (ms, zone) => new Date(ms).toLocaleString('sv-SE', { timeZone: zone }).replace(' ', 'T');
const offsetAt = (ms, zone) => Date.parse(`${clockIn(ms, zone)}Z`) - ms;
/** The instant of a clock in a zone; the second pass settles a guess across an offset change. */
const instantOf = (clock, zone) => {
  const wall = Date.parse(`${clock}Z`);
  return wall - offsetAt(wall - offsetAt(wall, zone), zone);
};

const humanDate = date => new Date(dateMs(date)).toLocaleDateString('en-AU',
  { weekday: 'short', day: 'numeric', month: 'short', year: 'numeric', timeZone: 'UTC' });

/**
 * The nine series. `dates` are the occurrences expected, in the series' own zone: all of them, or
 * the first few when it `ends` is false. `rule` is the stored rule line expected, and `repeat` the
 * meaning the event popup should give it.
 */
function buildFixtures(zone, now = Date.now()) {
  const today = clockIn(now, zone).slice(0, 10);
  const next = wanted => {
    let date = addDays(today, MIN_DAYS_AHEAD);
    while (!wanted(date)) date = addDays(date, 1);
    return date;
  };
  const nextDay = weekday => next(date => weekdayOf(date) === weekday);
  const otherZone = zone === 'Asia/Hong_Kong' ? 'Europe/Paris' : 'Asia/Hong_Kong';

  const weekly = nextDay(WEDNESDAY);
  const twoDays = nextDay(TUESDAY);
  const ordinal = next(date => date === secondTuesday(date));
  const ordinalUntil = secondTuesday(ordinal, 4);
  const monthly = next(date => dayOfMonth(date) <= 28);
  const daily = next(() => true);
  const yearly = next(date => !date.endsWith('02-29'));
  const allDay = nextDay(SUNDAY);
  const allDayUntil = addDays(allDay, 28);
  const zoned = nextDay(THURSDAY);
  const reminded = nextDay(MONDAY);

  // Morning and afternoon hours, clear of every hour daylight saving skips or repeats.
  const timed = (date, hour) => ({
    start: `${date}T${String(hour).padStart(2, '0')}:00:00`, end: `${date}T${String(hour + 1).padStart(2, '0')}:00:00`,
  });
  return [
    {
      title: 'MCP-146 weekly no end',
      args: { ...timed(weekly, 9), recurrenceRule: { frequency: 'weekly' } },
      rule: 'RRULE:FREQ=WEEKLY', dates: every(7, weekly, 4), ends: false,
      repeat: 'every week, with no end',
      also: `open the occurrence on ${humanDate(addDays(weekly, 7))} and choose Edit: three choices are offered ` +
        '("This event only", "This and all future occurrences", "All occurrences"). Cancel without saving',
    },
    {
      title: 'MCP-146 weekly two days',
      args: { ...timed(twoDays, 10), recurrenceRule: { frequency: 'weekly', byDay: ['tuesday', 'thursday'], count: 6 } },
      rule: 'RRULE:FREQ=WEEKLY;BYDAY=TU,TH;COUNT=6', dates: [0, 2, 7, 9, 14, 16].map(n => addDays(twoDays, n)), ends: true,
      repeat: 'every week on Tuesday and Thursday, 6 times',
    },
    {
      title: 'MCP-146 monthly 2nd Tuesday',
      args: { ...timed(ordinal, 11), recurrenceRule: { frequency: 'monthly', byDay: ['2nd tuesday'], until: ordinalUntil } },
      // A date `until` takes in the whole of that day in the event's zone.
      rule: `RRULE:FREQ=MONTHLY;BYDAY=2TU;UNTIL=${utcStamp(instantOf(`${addDays(ordinalUntil, 1)}T00:00:00`, zone) - 1000)}`,
      dates: [0, 1, 2, 3, 4].map(n => secondTuesday(ordinal, n)), ends: true,
      repeat: `every month on the 2nd Tuesday, last occurring on ${humanDate(ordinalUntil)} (the popup may give this as 5 times)`,
    },
    {
      title: 'MCP-146 monthly day of month',
      args: { ...timed(monthly, 12), recurrenceRule: { frequency: 'monthly', count: 3 } },
      rule: 'RRULE:FREQ=MONTHLY;COUNT=3', dates: [0, 1, 2].map(n => addMonths(monthly, n)), ends: true,
      repeat: `every month on day ${dayOfMonth(monthly)}, 3 times`,
    },
    {
      title: 'MCP-146 every 2nd day',
      args: { ...timed(daily, 13), recurrenceRule: { frequency: 'daily', interval: 2, count: 5 } },
      rule: 'RRULE:FREQ=DAILY;INTERVAL=2;COUNT=5', dates: every(2, daily, 5), ends: true,
      repeat: 'every 2 days, 5 times',
    },
    {
      title: 'MCP-146 yearly no end',
      args: { ...timed(yearly, 14), recurrenceRule: { frequency: 'yearly' } },
      rule: 'RRULE:FREQ=YEARLY', dates: [0, 12, 24].map(n => addMonths(yearly, n)), ends: false,
      repeat: 'every year, with no end',
    },
    {
      title: 'MCP-146 all-day weekly',
      args: { start: allDay, end: addDays(allDay, 1), recurrenceRule: { frequency: 'weekly', until: allDayUntil } },
      rule: `RRULE:FREQ=WEEKLY;UNTIL=${allDayUntil.replaceAll('-', '')}T000000Z`, dates: every(7, allDay, 5), ends: true,
      repeat: `every week, last occurring on ${humanDate(allDayUntil)} (the popup may give this as 5 times)`,
    },
    {
      title: 'MCP-146 weekly other zone',
      args: { ...timed(zoned, 10), timeZone: otherZone, recurrenceRule: { frequency: 'weekly', count: 4 } },
      rule: 'RRULE:FREQ=WEEKLY;COUNT=4', dates: every(7, zoned, 4), ends: true,
      repeat: 'every week, 4 times',
      also: `a second line gives the time in ${otherZone}, 10:00 to 11:00`,
    },
    {
      title: 'MCP-146 weekly reminders',
      args: {
        ...timed(reminded, 15), recurrenceRule: { frequency: 'weekly' },
        // Pop-ups only: an email reminder would send mail.
        reminders: [{ amount: 30, unit: 'minutes' }, { amount: 2, unit: 'hours' }],
      },
      rule: 'RRULE:FREQ=WEEKLY', dates: every(7, reminded, 4), ends: false,
      repeat: 'every week, with no end',
      also: 'two pop-up reminders, 30 minutes and 2 hours before',
    },
  ].map(fixture => {
    const { start, timeZone = zone } = fixture.args;
    const clock = start.slice(10);
    return { ...fixture, args: { reminders: [], ...fixture.args }, zone: timeZone, starts: fixture.dates.map(date => date + clock) };
  });
}
// --- end of the fixtures --------------------------------------------------------------------

/** Past the last occurrence by more than a month when the series ends, so an extra one shows. */
const expansionWindow = fixture => ({
  startMs: dateMs(fixture.dates[0]) - 2 * DAY,
  endMs: dateMs(fixture.dates.at(-1)) + (fixture.ends ? 45 : 2) * DAY,
});

/** An expanded DTSTART as the clock it shows in the series' zone; what cannot be placed there
 *  stays as the server spelled it, so it fails the comparison. */
function startShown(line, zone) {
  const m = /^DTSTART(;[^:]*)?:(\d{4})(\d\d)(\d\d)(?:T(\d\d)(\d\d)(\d\d)(Z?))?$/.exec(line ?? '');
  if (!m) return line ?? '(no DTSTART)';
  const [, params = '', y, mo, d, h, mi, s, z] = m;
  if (h === undefined) return `${y}-${mo}-${d}`;
  const clock = `${y}-${mo}-${d}T${h}:${mi}:${s}`;
  if (z) return clockIn(Date.parse(`${clock}Z`), zone);
  return params === `;TZID=${zone}` ? clock : line;
}

/** An occurrence as the web app should show it, on the configured zone's clock. */
function shownInApp(start, fixture, configuredZone) {
  if (!start.includes('T')) return `${humanDate(start)} (all day)`;
  const clock = clockIn(instantOf(start, fixture.zone), configuredZone);
  return `${humanDate(clock.slice(0, 10))} ${clock.slice(11, 16)}`;
}

const indent = s => s.split('\n').map(line => '  ' + line).join('\n');

// --- create -------------------------------------------------------------------------------

// Set before the first request that can change the account, so a throw after it says to clean up.
let minting = false;

/** The zone the built server runs with, or undefined when it cannot make a series at all. */
async function configuredZoneOf(client) {
  const tool = (await client.list()).tools.find(t => t.name === 'create_calendar_event');
  const properties = tool?.inputSchema?.properties ?? {};
  // A build without the parameter ignores it, and would write nine single events.
  check('the built server\'s create_calendar_event takes recurrenceRule', 'recurrenceRule' in properties,
    'recurrenceRule' in properties ? '' : 'run `npm run build` first');
  // The name can be followed by a note in brackets of its own.
  const zone = /configured zone \(([^\s)]+)/.exec(properties.timeZone?.description ?? '')?.[1];
  try {
    if (zone === undefined) throw new Error('none found in the timeZone description');
    clockIn(Date.now(), zone);
    check('the server reports a configured zone this probe can use', true, zone);
  } catch (err) {
    check('the server reports a configured zone this probe can use', false, err.message);
    return undefined;
  }
  return 'recurrenceRule' in properties ? zone : undefined;
}

const calendarIsListed = (body, url) => {
  const bare = u => u.replace(/\/+$/, '');
  try {
    const found = [];
    JSON.stringify(jsonOf(body), (key, value) => {
      if (typeof value === 'string' && /^(url|href)$/i.test(key)) found.push(bare(value));
      return value;
    });
    return found.includes(bare(url));
  } catch {
    return body.includes(bare(url));
  }
};

async function mintCollection(homeUrl, name) {
  const calendarUrl = new URL(`${mintedSegment()}/`, homeUrl).href;
  const mk = await dav('MKCALENDAR', calendarUrl, {
    body: `<?xml version="1.0" encoding="utf-8"?>\n` +
      `<c:mkcalendar xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav"><d:set><d:prop>` +
      `<d:displayname>${escapeXml(name)}</d:displayname>` +
      `<c:supported-calendar-component-set><c:comp name="VEVENT"/></c:supported-calendar-component-set>` +
      `</d:prop></d:set></c:mkcalendar>`,
  });
  check('MKCALENDAR created the temporary collection', succeeded(mk), outcomeOf(mk));
  return { calendarUrl, isMade: succeeded(mk) };
}

async function runCreate() {
  const client = createClient({ env: process.env });
  try {
    await client.init();
    const zone = await configuredZoneOf(client);
    if (zone === undefined) {
      console.error('\nStopping: nothing was written.');
      return;
    }
    // Before anything is minted, so that a fixture that cannot be built leaves nothing behind.
    const fixtures = buildFixtures(zone);

    const homeUrl = await discoverHome();
    console.log(`Temporary calendar display name: ${JSON.stringify(CAL_NAME)}`);

    const { minted, foreign } = await collectionsNamed(homeUrl);
    if (foreign.length) {
      check('no collection outside this probe carries the display name', false,
        `a calendar named ${JSON.stringify(CAL_NAME)} exists and is not this probe's`);
      console.error(`\nStopping: ${foreign.length} calendar(s) of that name have a path this probe did not mint, so they are`);
      console.error('real calendars. Nothing was written. Choose another name:');
      console.error(`  ${SCRIPT} create "MCP series probe calendar 2"`);
      return;
    }
    if (minted.length) {
      console.log(`\n${minted.length} earlier minted collection(s) under this name exist; this run leaves them alone,`);
      console.log('and `cleanup` will delete them all.');
    }

    minting = true;
    const { calendarUrl, isMade } = await mintCollection(homeUrl, CAL_NAME);
    if (!isMade) {
      // Terminal: any existing calendar used instead would be one `cleanup` must not delete.
      console.error('\nStopping: this probe never writes into a calendar it did not mint. No event was written.');
      return;
    }

    const ATTEMPTS = 5;
    let visible = false;
    for (let attempt = 1; attempt <= ATTEMPTS && !visible; attempt++) {
      visible = calendarIsListed(text(await client.call('list_calendars', {})), calendarUrl);
      if (!visible && attempt < ATTEMPTS) await new Promise(r => setTimeout(r, 1000 * attempt));
    }
    check('the freshly minted collection is listed by list_calendars', visible);
    if (!visible) return;

    for (const fixture of fixtures) await runFixture(client, calendarUrl, fixture, zone);

    const stored = await fetchResources(calendarUrl);
    console.log(`\n${'='.repeat(70)}`);
    check(`the collection holds exactly the ${fixtures.length} series this run wrote`,
      stored.length === fixtures.length, `found ${stored.length}`);
    console.log('\nThe series are LEFT IN PLACE for viewing. When you are done, this empties and deletes EVERY');
    console.log('collection this probe has minted under this name:');
    printCleanupCommand();
  } finally {
    client.close();
  }
}

async function runFixture(client, calendarUrl, fixture, configuredZone) {
  const { title, args } = fixture;
  console.log(`\n${'='.repeat(70)}\n${title}\n${'-'.repeat(70)}`);
  console.log(`create_calendar_event args: ${JSON.stringify(args)}`);
  try {
    // By URL, never by display name: only the URL names exactly one collection.
    const res = await client.call('create_calendar_event', { calendarId: calendarUrl, title, ...args });
    console.log(indent(redact(text(res))));
    check(`${title}: created`, !res.isError);

    const resource = (await fetchResources(calendarUrl)).find(r => summaryOf(r.data) === title);
    check(`${title}: stored`, resource !== undefined);
    if (!resource) return;
    console.log('\nStored resource:');
    console.log(indent(redact(unfold(resource.data))));

    const blocks = eventBlocks(resource.data);
    const rules = blocks.flatMap(block => linesNamed(block, 'RRULE'));
    check(`${title}: the stored rule is the one expected`, rules.length === 1 && rules[0] === fixture.rule,
      `expected ${fixture.rule}, stored ${rules.join(' and ') || 'none'}`);
    // The expansion comes back in UTC, so only the stored start shows the zone.
    const wantedStart = args.start.includes('T')
      ? `DTSTART;TZID=${fixture.zone}:${args.start.replace(/[-:]/g, '')}`
      : `DTSTART;VALUE=DATE:${args.start.replaceAll('-', '')}`;
    const storedStart = linesNamed(blocks[0], 'DTSTART')[0];
    check(`${title}: the stored start is the one expected`, storedStart === wantedStart,
      `expected ${wantedStart}, stored ${storedStart ?? 'none'}`);
    const alarms = (resource.data.replace(/\n[ \t]/g, '').match(/^BEGIN:VALARM$[\s\S]*?^END:VALARM$/gm) ?? [])
      .map(alarm => /^ACTION[;:].*$/m.exec(alarm)?.[0] ?? '(no ACTION)');
    check(`${title}: ${args.reminders.length} reminder(s) stored, each a pop-up`,
      alarms.length === args.reminders.length && alarms.every(action => action === 'ACTION:DISPLAY'),
      `stored ${alarms.join(', ') || 'none'}`);

    const window = expansionWindow(fixture);
    const expanded = (await fetchResources(calendarUrl, window)).find(r => r.href === resource.href);
    const lines = eventBlocks(expanded?.data ?? '').map(block => linesNamed(block, 'DTSTART')[0]);
    console.log(`\nExpanded by the server over ${utcStamp(window.startMs)} to ${utcStamp(window.endMs)}, ${lines.length} occurrence(s):`);
    for (const line of lines) console.log(`  ${line ?? '(no DTSTART)'}  =  ${startShown(line, fixture.zone)}`);
    const shown = lines.map(line => startShown(line, fixture.zone)).sort();
    check(`${title}: the expanded starts are the ones expected`,
      shown.length === fixture.starts.length && shown.every((start, i) => start === fixture.starts[i]),
      `expected ${fixture.starts.join(', ')} (${fixture.zone})`);

    console.log('\nLook for in the client:');
    console.log(`  first three: ${fixture.starts.slice(0, 3).map(start => shownInApp(start, fixture, configuredZone)).join('; ')}`);
    console.log(`  the event popup says, in some wording: ${fixture.repeat}`);
    if (fixture.also) console.log(`  ${fixture.also}`);
  } catch (err) {
    check(`${title}: written and read back without an error`, false, redact(err?.message ?? String(err)));
  }
}

// --- the phases between create and cleanup, but dump: what a write to a stored series does
// Run against the calendar `create` made. A PASS or FAIL line is something this server's own tool
// promises, or a step the phase needs; a MEASURED line is a fact about Fastmail and never fails.
// Neither prints an id, an href or an etag; `dump`, below, prints ids. Every raw write but those of
// `guests2`, `answers`, `reset` and `utc` goes through `writeRaw`, which refuses a URL outside a minted collection and turns
// scheduling off. The raw records are the probe's own and, but for the invitations and those of `utc`,
// `seed328`, `seed328b`, `seed328c`, `seed328d`, `seed328e`, `seed328f`, `seed343`, `seed343b` and `float328`, go at the end of the phase, so each other phase can be run again; `tool` and `app` then take the next occurrence that has
// not been edited.

const measured = (label, value) => console.log(`MEASURED ${label}: ${value}`);
const yesNo = value => (value ? 'yes' : 'no');
/** A promise of the tool on a series this server made; a measurement on one the web app made. */
const report = (strict, label, ok, detail = '') =>
  (strict ? check(label, ok, detail) : measured(label, yesNo(ok) + (detail && ` (${detail})`)));

async function section(title, run) {
  console.log(`\n${'='.repeat(70)}\n${title}\n${'-'.repeat(70)}`);
  try {
    return await run();
  } catch (err) {
    check(`${title}: ran to its end`, false, publishable(err?.message ?? String(err)));
    return undefined;
  }
}

/** A message without the ids and addresses in it: each is quoted or a URL, but for the id create gives. */
const scrubbed = message => redact(String(message).replace(/(?<![^\s"'(:])[\w-]+@fastmail-mcp\b/g, '<id>')).replace(/"[^"]*"/g, '"..."').replace(/\s+/g, ' ');
const publishable = message => scrubbed(message).slice(0, 1000);

/** The one collection `create` minted under this name. With several, nothing says which holds the
 *  series the operator made in the web app. */
async function theCollection() {
  const { minted } = await collectionsNamed(await discoverHome());
  check(`exactly one collection minted by this probe is named ${JSON.stringify(CAL_NAME)}`, minted.length === 1, `found ${minted.length}`);
  return minted.length === 1 ? minted[0] : undefined;
}

// --- reading a record: property lines, and the reminders apart from them

const unfold = data => data.replace(/\r\n/g, '\n').replace(/\n[ \t]/g, '');
const recordBlocks = data => [...unfold(data).matchAll(/^BEGIN:VEVENT\n([\s\S]*?)^END:VEVENT$/gm)].map(([, body]) => ({
  lines: body.replace(/^BEGIN:VALARM\n[\s\S]*?^END:VALARM\n/gm, '').split('\n').filter(Boolean),
  alarms: [...body.matchAll(/^BEGIN:VALARM\n([\s\S]*?)^END:VALARM$/gm)].map(([, alarm]) => alarm.split('\n').filter(Boolean)),
}));
const prop = (block, name) => linesNamed(block?.lines ?? [], name)[0];
const valueOf = line => line?.slice(line.lastIndexOf(':') + 1);
const nameOf = line => /^[\w.-]+/.exec(line)?.[0] ?? '(unnamed)';
const triggersOf = block => (block?.alarms ?? []).map(alarm => valueOf(linesNamed(alarm, 'TRIGGER')[0]) ?? '(none)').sort();

/** The names of the properties that differ between two sets of lines: `-` gone, `+` new. */
function namesDiffering(from, to) {
  const gone = [...from];
  const added = to.filter((line) => {
    const at = gone.indexOf(line);
    if (at !== -1) gone.splice(at, 1);
    return at === -1;
  });
  return [...new Set([...gone.map(line => `-${nameOf(line)}`), ...added.map(line => `+${nameOf(line)}`)])].sort().join(' ') || 'none';
}
const flagOf = block => valueOf(prop(block, 'X-JMAP-USEDEFAULTALERTS')) ?? 'absent';
/** A block's lines and its alarms', but for what the server may write again on a block that follows
 *  the calendar's default reminders: the flag line's parameters, and all of an alarm but its trigger. */
const allLines = (block, ...except) => [
  ...block.lines.filter(line => !except.includes(nameOf(line)))
    .map(line => (nameOf(line) === 'X-JMAP-USEDEFAULTALERTS' ? `X-JMAP-USEDEFAULTALERTS:${flagOf(block)}` : line)),
  ...(flagOf(block) === 'TRUE' ? triggersOf(block).map(trigger => `VALARM.TRIGGER:${trigger}`)
    : block.alarms.flatMap(alarm => alarm.map(line => `VALARM.${line}`))),
];

const wallMs = value => Date.parse(`${value.slice(0, 4)}-${value.slice(4, 6)}-${value.slice(6, 8)}T` +
  (value.length > 8 ? `${value.slice(9, 11)}:${value.slice(11, 13)}:${value.slice(13, 15)}Z` : '00:00:00Z'));
/** A date line moved on its own clock. */
const shiftLine = (line, ms) => {
  const value = valueOf(line);
  const moved = utcStamp(wallMs(value) + ms);
  return line.slice(0, line.length - value.length) + (value.length === 8 ? moved.slice(0, 8) : moved.slice(0, value.length));
};
/** What a date line names: a date, or an instant in UTC. */
function keyOf(line) {
  if (line === undefined) return undefined;
  const value = valueOf(line);
  const zone = /;TZID="?([^":;]+)/.exec(line)?.[1];
  return zone === undefined ? value : utcStamp(instantOf(new Date(wallMs(value)).toISOString().slice(0, 19), zone));
}
/** The lines that say when a block happens, moved on their own clock. A repeating event can be
 *  stored with an end or with a length, which moves with its start. */
const timeLines = (lines, ms = 0) => ['DTSTART', 'DTEND', 'DURATION'].flatMap(name => linesNamed(lines, name))
  .map(line => (nameOf(line) === 'DURATION' ? line : shiftLine(line, ms)));
/** What the end of a block's lines names, whichever of the two is stored. Weeks and days of a length
 *  are counted on the start's own clock, hours and less as time that passes. */
function endKeyOf(lines) {
  const [start, end, length] = ['DTSTART', 'DTEND', 'DURATION'].map(name => linesNamed(lines, name)[0]);
  if (end !== undefined || length === undefined) return keyOf(end);
  const parts = /^P(?=.)(?:(\d+)W)?(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:(\d+)S)?)?$/.exec(valueOf(length));
  if (!parts) throw new Error('a stored length is in a form this probe cannot read');
  const [weeks, days, hours, minutes, seconds] = parts.slice(1).map(part => Number(part ?? 0));
  const from = keyOf(shiftLine(start, (weeks * 7 + days) * DAY));
  return from.length === 8 ? from : utcStamp(wallMs(from) + ((hours * 60 + minutes) * 60 + seconds) * 1000).slice(0, from.length);
}
/** A key in the spelling the tools take. */
const isoOf = key => new Date(wallMs(key)).toISOString().slice(0, key.length === 8 ? 10 : 19) + (key.length === 8 ? '' : 'Z');
const formOf = line => (/;VALUE=DATE[;:]/.test(line) ? 'VALUE=DATE' : /;TZID=/.test(line) ? 'TZID' : line.endsWith('Z') ? 'UTC' : 'floating');

/** The occurrence an expanded block is: only a series' unedited first one has no RECURRENCE-ID. */
const shownKey = block => keyOf(prop(block, 'RECURRENCE-ID') ?? prop(block, 'DTSTART'));
const byKey = blocks => new Map(blocks.map(block => [shownKey(block), block]));
const editedKey = block => keyOf(prop(block, 'RECURRENCE-ID'));
const seriesBlock = blocks => blocks.find(block => editedKey(block) === undefined);

const pathOf = href => decodeURIComponent(new URL(href, ROOT).pathname);
/** What a REPORT answered for one record. */
function answerFor(xml, href) {
  const response = elAll(xml, 'response').find(r => pathOf((el(r, 'href') ?? '').trim()) === pathOf(href));
  if (response === undefined) return { answer: 'no response', blocks: [] };
  const data = unescapeXml(el(response, 'calendar-data') ?? '');
  const blocks = recordBlocks(data);
  return { answer: data.trim() ? `a response with ${blocks.length} event(s)` : 'a response with no calendar data', blocks };
}
const expansionOf = async (calendarUrl, href, window) =>
  answerFor(await davRead('REPORT', calendarUrl, calendarQuery(window), '1'), href);
const recordAt = async (calendarUrl, href) =>
  recordBlocks((await fetchResources(calendarUrl)).find(r => r.href === href)?.data ?? '');
const seriesTitled = async (calendarUrl, title) =>
  (await fetchResources(calendarUrl)).find(r => prop(seriesBlock(recordBlocks(r.data)), 'SUMMARY') === `SUMMARY:${title}`);

// --- calling the tool

/** The tool's own words in a rejection, and the error's code: the harness gives a JSON-RPC error as
 *  its JSON, which escapes the quotes `publishable` pairs up. Any other rejection is the harness's
 *  own, the server having gone without answering. */
function rejectionOf(err) {
  const message = err?.message ?? String(err);
  const [prefix] = /^JSON-RPC error: /.exec(message) ?? [];
  if (prefix === undefined) return { message, noAnswer: true };
  try {
    const { message: said = message, code } = JSON.parse(message.slice(prefix.length));
    return { message: said, code };
  } catch {
    return { message };
  }
}

async function callTool(client, name, args) {
  try {
    const res = await client.call(name, args);
    return { failed: Boolean(res.isError), message: text(res), data: res.content?.[1]?.text };
  } catch (err) {
    const rejection = rejectionOf(err);
    if (rejection.noAnswer) check(`${name} answered`, false, publishable(rejection.message));
    return { failed: true, ...rejection };
  }
}

function verdictOf({ failed, message, noAnswer }) {
  if (noAnswer) return 'no answer';
  if (!failed) {
    return /^(Not confirmed|Not as asked)/.exec(message)?.[0] ?? (message.startsWith('Calendar event updated.') ? 'updated'
      : message.startsWith('Nothing was written:') ? 'nothing written' : 'unrecognised');
  }
  if (message.includes('could not be changed as asked, because')) return 'undone';
  if (message.includes('read as unchanged just afterwards')) return 'write error, series reads unchanged';
  return message.includes('server returned') ? 'write refused by the calendar server' : 'refused';
}
const firstClause = message => publishable(message).split(/[.:;](?:\s|$)/)[0];
/** The verdict, and for anything but a plain success the first clause of what the tool said. */
const answerClass = (answer, verdict) => (['updated', 'nothing written'].includes(verdict) ? verdict : `${verdict}: ${firstClause(answer.message)}`);

const updateEvent = (client, url, args) => {
  if (!isMinted(new URL('.', url).href)) throw new Error('refusing a write outside a collection this probe minted');
  return callTool(client, 'update_calendar_event', { eventId: url, ...args });
};

// --- the number and the stamps, by the table under "The number and the stamps" in
// docs/reference/calendar.md

const STAMPS = ['DTSTAMP', 'LAST-MODIFIED'];
const numberIn = block => Number(valueOf(prop(block, 'SEQUENCE')) ?? 0);

/** Whether changing one occurrence raises the number, and the place of the change in the record's
 *  history that says so. `existing` is the block the occurrence already had, if any; `quiet` a change
 *  of reminders or free/busy alone. */
function placeOfChange(before, existing, quiet) {
  const edited = before.filter(block => editedKey(block) !== undefined).length;
  const excluded = linesNamed(seriesBlock(before).lines, 'EXDATE').flatMap(line => valueOf(line).split(',')).length;
  if (edited + excluded === 0) return { raises: true, place: 'the first change to any one occurrence of this record' };
  const earlier = `the record has ${edited} edited and ${excluded} deleted occurrence(s) already`;
  if (!existing) return { raises: false, place: `a first change to an untouched occurrence, and ${earlier}` };
  return quiet ? { raises: false, place: `a change of only reminders to an occurrence edited before, and ${earlier}` }
    : { raises: true, place: `another change to an occurrence edited before, and ${earlier}` };
}

/** The number and the stamps after a write. `pairs` holds each block stored after it beside the one
 *  it came from: for a new block, the series' own. */
function compareNumbers(strict, label, { before, pairs, calledAt, raises, place }) {
  const highest = Math.max(...before.map(numberIn));
  const wanted = highest + (raises ? 1 : 0);
  const after = pairs.map(([, is]) => is);
  measured(`${label}: this change is`, `${place}, so the number should ${raises ? 'rise by one' : 'not rise'}`);
  measured(`${label}: SEQUENCE per stored block`, `${before.map(numberIn).join(', ')} before, ${after.map(numberIn).join(', ')} after`);
  report(strict, `${label}: every stored block has SEQUENCE ${wanted}, ${raises ? 'one above the highest before' : 'the highest before'}`,
    after.length > 0 && after.every(block => numberIn(block) === wanted));

  const stampsOf = block => STAMPS.map(name => valueOf(prop(block, name)));
  const movedOn = pairs.filter(([was, is]) => stampsOf(was).join() !== stampsOf(is).join()).length;
  measured(`${label}: ${STAMPS.join(' or ')} moved`, movedOn === 0 ? 'no' : movedOn === pairs.length ? 'yes, on every block' : `on ${movedOn} of ${pairs.length} blocks`);
  if (raises) {
    report(strict, `${label}: every block's ${STAMPS.join(' and ')} are the time of this write`,
      after.length > 0 && after.every(block => stampsOf(block).every(stamp => stamp !== undefined && stamp >= calledAt)));
  } else {
    report(strict, `${label}: every block keeps its ${STAMPS.join(' and ')}, a new one having the series'`, after.length > 0 && movedOn === 0);
  }
  return wanted;
}

const EXPANSION_DAYS = 200;

/**
 * Change one occurrence with update_calendar_event, then compare the stored record and the
 * server's expansion with what they were. `occurrences` are the numbers to choose from, 0 the
 * first; `change`, given the lines that say when the occurrence is, gives the tool's arguments and
 * the property lines they should leave, and says when it is `quiet` (see `placeOfChange`).
 */
async function changeOne({ client, calendarUrl }, { label, title, stepDays, occurrences, strict, change }) {
  const resource = await seriesTitled(calendarUrl, title);
  if (!resource) {
    report(strict, `${label}: the series is in the calendar`, false);
    return undefined;
  }
  const { href } = resource;
  const before = recordBlocks(resource.data);
  const series = seriesBlock(before);
  const startLine = prop(series, 'DTSTART');
  const first = wallMs(valueOf(startLine));
  const window = { startMs: first - 2 * DAY, endMs: first + EXPANSION_DAYS * DAY };
  const shownBefore = byKey((await expansionOf(calendarUrl, href, window)).blocks);
  const startOf = n => shiftLine(startLine, n * stepDays * DAY);
  const listed = occurrences.filter(n => shownBefore.has(keyOf(startOf(n))));
  const isEdited = n => before.some(block => editedKey(block) === keyOf(startOf(n)));
  const number = listed.find(n => !isEdited(n)) ?? listed.at(-1);
  if (number === undefined) throw new Error('the server lists none of the occurrences to choose from');

  const ownStart = startOf(number);
  const ownTimes = timeLines(series.lines, number * stepDays * DAY);
  const key = keyOf(ownStart);
  const existing = before.find(block => editedKey(block) === key);
  const { args, lines = [], triggers, quiet = false } = change({ ownTimes });
  console.log(`Occurrence ${number + 1} of ${JSON.stringify(title)}${existing ? ', already edited on its own' : ''}: ${Object.keys(args).join(', ')}`);

  const calledAt = utcStamp(Date.now());
  const answer = await updateEvent(client, abs(href), { occurrence: isoOf(key), ...args });
  const verdict = verdictOf(answer);
  check(`${label}: the tool made the change`, verdict === 'updated', verdict === 'updated' ? verdict : `${verdict}: ${publishable(answer.message)}`);

  const after = await recordAt(calendarUrl, href);
  const shownAfter = byKey((await expansionOf(calendarUrl, href, window)).blocks);
  const result = { href, number, key, before, after, shownBefore, shownAfter, verdict, message: answer.message };
  if (verdict !== 'updated') {
    const sameBlocks = before.length === after.length && before.every((block, i) => namesDiffering(allLines(block), allLines(after[i])) === 'none');
    measured(`${label}: the stored record is as it was before the call`, yesNo(sameBlocks));
    return result;
  }

  const edited = after.find(block => editedKey(block) === key);
  const source = existing?.lines ?? [
    ...series.lines.filter(line => !['RRULE', 'EXDATE', 'DTSTART', 'DTEND', 'DURATION'].includes(nameOf(line))),
    ...ownTimes, `RECURRENCE-ID${ownStart.slice('DTSTART'.length)}`,
  ];
  const stamps = [...STAMPS, 'SEQUENCE'];
  const expected = [...source.filter(line => !lines.some(changed => nameOf(changed) === nameOf(line))), ...lines]
    .filter(line => !stamps.includes(nameOf(line)));
  // The end is compared by what it names, since either form of it can be stored.
  const wantedEnd = endKeyOf(expected);
  const told = lines.filter(line => !['DTEND', 'DURATION'].includes(nameOf(line)));
  report(strict, `${label}: the occurrence's own block holds the change`, edited !== undefined &&
    told.every(line => edited.lines.includes(line)) && endKeyOf(edited.lines) === wantedEnd &&
    (triggers === undefined || triggersOf(edited).join() === triggers.join()));
  measured(`${label}: that block's end is stored as`, ['DTEND', 'DURATION'].filter(name => prop(edited, name)).join(' and ') || 'nothing');
  measured(`${label}: properties of that block other than ${stamps.join(', ')} that differ from the ${existing ? 'block it had' : 'series\' own'} with the change made`,
    namesDiffering(expected, (edited?.lines ?? []).filter(line => !stamps.includes(nameOf(line)))));
  measured(`${label}: reminders on that block`, `${(existing ?? series).alarms.length} before, ${edited?.alarms.length ?? 0} after`);

  const { raises, place } = placeOfChange(before, existing, quiet);
  const free = raises ? ['SEQUENCE', ...STAMPS] : ['SEQUENCE'];
  const apart = raises ? `${free.join(', ')}, which a raised number moves` : 'SEQUENCE';
  const others = blocks => blocks.filter(block => editedKey(block) !== key);
  const [was, is] = [others(before), others(after)];
  const changedNames = is.map((block) => {
    const same = was.find(b => editedKey(b) === editedKey(block));
    return same ? namesDiffering(allLines(same, ...free), allLines(block, ...free)) : 'a new block';
  }).filter(names => names !== 'none');
  report(strict, `${label}: the record's ${was.length} other block(s) are unchanged apart from ${apart}`,
    was.length === is.length && changedNames.length === 0, changedNames.join('; '));
  const sequence = compareNumbers(strict, label, {
    before, calledAt, raises, place, pairs: after.map(block => [before.find(b => editedKey(b) === editedKey(block)) ?? series, block]),
  });

  const shown = shownAfter.get(key);
  const [toldTimes, toldRest] = [true, false].map(isStart => told.filter(line => (nameOf(line) === 'DTSTART') === isStart));
  report(strict, `${label}: the server's expansion shows the change`, shown !== undefined &&
    toldRest.every(line => shown.lines.includes(line)) && toldTimes.every(line => keyOf(prop(shown, 'DTSTART')) === keyOf(line)) &&
    endKeyOf(shown.lines) === wantedEnd && (triggers === undefined || triggersOf(shown).join() === triggers.join()));
  measured(`${label}: the expanded occurrence carries the stored block's SEQUENCE`,
    prop(shown, 'SEQUENCE') === undefined ? 'no SEQUENCE at all' : yesNo(numberIn(shown) === sequence));
  const stamp = valueOf(prop(shown, 'DTSTAMP'));
  measured(`${label}: the expanded occurrence carries the stored block's DTSTAMP`,
    stamp === undefined ? 'no DTSTAMP at all' : yesNo(stamp === valueOf(prop(edited, 'DTSTAMP'))));
  const moved = [...shownBefore].filter(([k]) => k !== key)
    .map(([k, block]) => (shownAfter.has(k) ? namesDiffering(allLines(block, ...free), allLines(shownAfter.get(k), ...free)) : 'no longer listed'))
    .filter(names => names !== 'none');
  report(strict, `${label}: every other expanded occurrence is unchanged apart from ${apart}`, moved.length === 0 && shownAfter.size === shownBefore.size,
    `${shownBefore.size - 1} compared, ${moved.length} changed${moved.length ? `: ${[...new Set(moved)].join('; ')}` : ''}`);
  return result;
}

/** get_calendar_event with `occurrence` against the title, times and location it should give. */
async function readOne({ client, zone }, label, href, key, want) {
  const answer = await callTool(client, 'get_calendar_event', { eventId: abs(href), occurrence: isoOf(key) });
  if (answer.failed) {
    check(label, false, publishable(answer.message));
    return;
  }
  const event = jsonOf(answer.message);
  const onClock = k => (k.length === 8 ? isoOf(k) : clockIn(wallMs(k), zone));
  const wanted = { title: want.title, start: onClock(want.start), end: onClock(want.end), location: want.location };
  const wrong = Object.keys(wanted).filter(name => event[name] !== wanted[name]);
  check(label, wrong.length === 0, wrong.length ? `differs in ${wrong.join(', ')}` : 'title, start, end and location');
}

const between = (from, to) => Array.from({ length: to - from + 1 }, (_, i) => from + i);
const RUN = utcStamp(Date.now());
const retitled = () => ({ args: { title: `MCP-146 changed ${RUN}` }, lines: [`SUMMARY:MCP-146 changed ${RUN}`] });
// A pop-up, and not one any fixture or calendar default is likely to have already.
const reminded = () => ({ args: { reminders: [{ amount: 47, unit: 'minutes' }], replaceReminders: true }, triggers: ['-PT47M'], quiet: true });
const HOUR = 60 * 60 * 1000;

async function runTool(client, calendarUrl, zone) {
  const context = { client, calendarUrl, zone };
  const weekly = { title: 'MCP-146 weekly no end', stepDays: 7, strict: true };
  // The second occurrence is never edited here: it is the unedited one read back below.
  const free = between(2, 24);

  const titled = await section('A1. A title on an occurrence in the middle', () =>
    changeOne(context, { ...weekly, label: 'title', occurrences: free, change: retitled }));
  const moved = await section('A2. A time move of another occurrence', () =>
    changeOne(context, {
      ...weekly, label: 'time move', occurrences: free,
      change: ({ ownTimes }) => {
        const lines = timeLines(ownTimes, 3 * HOUR);
        return { args: { start: isoOf(keyOf(linesNamed(lines, 'DTSTART')[0])), end: isoOf(endKeyOf(lines)) }, lines };
      },
    }));
  if (titled) {
    await section('A3. A second change to the occurrence A1 edited', () =>
      changeOne(context, {
        ...weekly, label: 'second change', occurrences: [titled.number],
        change: () => ({ args: { location: `Room ${RUN}` }, lines: [`LOCATION:Room ${RUN}`] }),
      }));
  }
  await section('A4. An occurrence of an all-day series', () =>
    changeOne(context, { label: 'all-day', title: 'MCP-146 all-day weekly', stepDays: 7, strict: true, occurrences: between(1, 4), change: retitled }));
  await section('A5. The reminders of one occurrence, in a series with its own', () =>
    changeOne(context, { label: 'reminders', title: 'MCP-146 weekly reminders', stepDays: 7, strict: true, occurrences: free, change: reminded }));

  await section('A6. get_calendar_event on one occurrence', async () => {
    const resource = await seriesTitled(calendarUrl, weekly.title);
    if (!resource) throw new Error('the weekly series is not in the calendar');
    const series = seriesBlock(recordBlocks(resource.data));
    const own = (n, { movedBy = 0, ...more } = {}) => {
      const lines = timeLines(series.lines, n * 7 * DAY + movedBy);
      return { title: weekly.title, start: keyOf(linesNamed(lines, 'DTSTART')[0]), end: endKeyOf(lines), ...more };
    };
    await readOne(context, 'read: an unedited occurrence gives the series\' content at its own times', resource.href, own(1).start, own(1));
    if (titled) {
      await readOne(context, 'read: the occurrence A1 and A3 edited gives its own content', resource.href, titled.key,
        own(titled.number, { title: `MCP-146 changed ${RUN}`, location: `Room ${RUN}` }));
    }
    if (moved) {
      await readOne(context, 'read: the occurrence A2 moved gives its new times', resource.href, moved.key, own(moved.number, { movedBy: 3 * HOUR }));
    }
  });

  await withRawRecords(calendarUrl, async (raw) => {
    await section('A7. The reminders of one occurrence, in a series on the calendar\'s default reminders', () => changeOneOnDefaults(context, raw));
    await runSeriesChanges(context, raw);
  });
}

// --- tool, on series made for one case each and removed after it: default reminders, whole series

const defaultAlarms = block => block.alarms.filter(alarm => linesNamed(alarm, 'X-JMAP-DEFAULT-ALARM').length).length;
const followsDefaults = block => block !== undefined && flagOf(block) === 'TRUE' && defaultAlarms(block) > 0;

async function changeOneOnDefaults(context, raw) {
  const title = `MCP-146 tool defaults ${RUN}`;
  if (!await makeWithTool(context, raw, title)) return;
  const label = 'defaults';
  const result = await changeOne(context, { label, title, stepDays: 7, strict: true, occurrences: [2], change: reminded });
  if (!result) return;
  describeDefaults(label, result);
  const { key, before, after, shownBefore, shownAfter } = result;
  const untouched = shown => [...shown].filter(([k]) => k !== key).map(([, block]) => block);
  const all = blocks => blocks.length > 0 && blocks.every(followsDefaults);
  check(`${label}: before the change the series block and every occurrence listed follow the defaults (flag TRUE, a default alarm)`,
    followsDefaults(seriesBlock(before)) && all([...shownBefore.values()]));
  check(`${label}: after it the series block still follows the defaults`, followsDefaults(seriesBlock(after)));
  check(`${label}: after it every untouched occurrence still follows the defaults`, all(untouched(shownAfter)), `${untouched(shownAfter).length} compared`);
  const changed = after.filter(block => !followsDefaults(block));
  check(`${label}: the changed occurrence's block is the only one off them, with no default alarm`,
    changed.length === 1 && editedKey(changed[0]) === key && flagOf(changed[0]) !== 'TRUE' && defaultAlarms(changed[0]) === 0);
}

const nthStart = (series, n) => shiftLine(prop(series, 'DTSTART'), n * 7 * DAY);

/** A weekly series with no reminders made for one case, its occurrence number `exclude` deleted by a
 *  raw write and its number `edit.n` changed through the tool; undefined, a check having failed,
 *  when it could not be made so. */
async function seriesFor(context, raw, name, { exclude, edit } = {}) {
  const title = `MCP-146 tool ${name} ${RUN}`;
  const made = await makeWithTool(context, raw, title, { reminders: [] });
  if (!made) return undefined;
  const stored = await raw.read(made);
  const series = seriesBlock(recordBlocks(stored.text));
  if (exclude !== undefined) {
    const line = exclusionOf(nthStart(series, exclude));
    const put = await writeRaw('PUT', made.url, stored.text.replace(/^BEGIN:VEVENT\r?$/m, () => `BEGIN:VEVENT\r\n${line}\r`), { 'If-Match': stored.etag ?? '*' });
    check(`${name}: occurrence ${exclude + 1} deleted first, by a raw write`, succeeded(put), outcomeOf(put));
    if (!succeeded(put)) return undefined;
  }
  if (edit) {
    const answer = await updateEvent(context.client, made.url, { occurrence: isoOf(keyOf(nthStart(series, edit.n))), ...edit.args });
    const verdict = verdictOf(answer);
    check(`${name}: occurrence ${edit.n + 1} given its own ${Object.keys(edit.args).join(' and ')} first`, verdict === 'updated', answerClass(answer, verdict));
    if (verdict !== 'updated') return undefined;
  }
  return { ...made, title };
}

/** What a block says apart from its number and stamps: its end by what it names, its reminders by
 *  their triggers, and the default-reminders flag as on or not, since FALSE and no flag say the same. */
const stateOf = ({ lines, triggers }) => [
  ...lines.filter(line => !['SEQUENCE', ...STAMPS, 'DTEND', 'DURATION', 'X-JMAP-USEDEFAULTALERTS'].includes(nameOf(line))),
  `END:${endKeyOf(lines)}`, `REMINDERS:${triggers.join()}`, `FOLLOWS-DEFAULTS:${yesNo(flagOf({ lines }) === 'TRUE')}`,
];
/** What a person sees of an expanded occurrence, and which one it is. */
const occurrenceState = ({ lines, triggers }) => [
  ...['RECURRENCE-ID', 'DTSTART'].map(name => `${name}:${keyOf(linesNamed(lines, name)[0])}`), `END:${endKeyOf(lines)}`,
  ...['SUMMARY', 'LOCATION'].flatMap(name => linesNamed(lines, name)), `REMINDERS:${triggers.join()}`,
].join('\n');
const contentOf = block => ({ lines: block.lines, triggers: triggersOf(block) });

/**
 * Change a whole series with update_calendar_event, then compare the stored record and the server's
 * expansion with what they should be. `args` and `becomes` are given the series block: `becomes`
 * turns the content of a block, stored or expanded, into what the change should leave of it, and
 * `listed`, where the change alters which occurrences there are, gives the expansion instead.
 */
async function changeSeries({ client }, raw, record, { label, args, place, raises = true, verdict: wanted = 'updated', becomes = content => content, listed }) {
  const stored = await raw.read(record);
  const before = recordBlocks(stored.text);
  const series = seriesBlock(before);
  const shownBefore = (await raw.expand(record)).blocks;
  const passed = args(series);
  console.log(`The whole series, ${before.length - 1} edited and ${linesNamed(series.lines, 'EXDATE').length} deleted occurrence(s) stored: ${Object.keys(passed).join(', ')}`);

  const calledAt = utcStamp(Date.now());
  const answer = await updateEvent(client, record.url, { series: true, ...passed });
  const verdict = verdictOf(answer);
  check(`${label}: the tool's answer is "${wanted}"`, verdict === wanted, answerClass(answer, verdict));

  const now = await raw.read(record);
  const after = recordBlocks(now.text);
  const shownAfter = (await raw.expand(record)).blocks;
  const etags = stored.etag && now.etag ? (stored.etag === now.etag ? 'the same' : 'another') : 'missing from a read';
  if (verdict !== wanted) {
    measured(`${label}: the stored record is as it was before the call`, `${yesNo(stored.text === now.text)}, ETag: ${etags}`);
    return undefined;
  }

  const change = block => becomes(contentOf(block), series);
  const expected = before.map(block => ({ was: block, content: change(block) }));
  const nameOfBlock = lines => keyOf(linesNamed(lines, 'RECURRENCE-ID')[0]);
  const pairs = after.map(is => [expected.find(({ content }) => nameOfBlock(content.lines) === editedKey(is)), is]);
  const differing = pairs.map(([want, is]) => (want ? namesDiffering(stateOf(want.content), stateOf(contentOf(is))) : 'an unexpected block')).filter(names => names !== 'none');
  check(`${label}: the ${expected.length} stored block(s) hold the change and nothing else but SEQUENCE and stamps differs`,
    after.length === expected.length && differing.length === 0, `${after.length} stored${differing.length ? `, differing in ${differing.join('; ')}` : ''}`);
  measured(`${label}: the end of each block is stored as`, after.map(block => ['DTEND', 'DURATION'].filter(name => prop(block, name)).join(' and ') || 'nothing').join(', '));
  compareNumbers(true, label, { before, calledAt, raises, place, pairs: pairs.map(([want, is]) => [want?.was ?? series, is]) });

  const wantedShown = (listed ? listed(series) : shownBefore.map(change)).map(occurrenceState).sort();
  const gotShown = shownAfter.map(block => occurrenceState(contentOf(block))).sort();
  check(`${label}: the server's expansion lists the ${wantedShown.length} occurrence(s) the change should leave, as it should leave them`,
    shownBefore.length > 0 && wantedShown.length === gotShown.length && wantedShown.every((state, i) => state === gotShown[i]),
    `${shownBefore.length} listed before, ${gotShown.length} after, ${gotShown.filter(state => !wantedShown.includes(state)).length} not as expected`);
  if (wanted === 'nothing written') check(`${label}: the record's ETag and text are unchanged`, etags === 'the same' && stored.text === now.text, `ETag: ${etags}`);
  else measured(`${label}: the record's ETag after the write, against the one before`, etags);
  return answer;
}

/** `content` with each line `change` gives another for replaced, and each it gives `null` for gone. */
const withLines = ({ lines, triggers }, change) => ({ lines: lines.map(line => change(line)).filter(line => line !== null), triggers });

async function runSeriesChanges(context, raw) {
  const { reminders, replaceReminders } = reminded().args;
  const ownTitle = `MCP-146 tool own title ${RUN}`;
  // Each case's changes before the one it measures are part of what the number should do.
  await section('A8. The title of a whole series, one of whose occurrences has its own location', async () => {
    const record = await seriesFor(context, raw, 'title', { edit: { n: 2, args: { location: `Room ${RUN}` } } });
    if (!record) return;
    const title = `MCP-146 tool retitled ${RUN}`;
    await changeSeries(context, raw, record, {
      label: 'series title', place: 'a title change of the whole series', args: () => ({ title }),
      becomes: content => withLines(content, line => (line === `SUMMARY:${record.title}` ? `SUMMARY:${title}` : line)),
    });
  });

  await section('A9. Only the reminders of a whole series, one of whose occurrences has its own title', async () => {
    const record = await seriesFor(context, raw, 'reminders', { edit: { n: 2, args: { title: ownTitle } } });
    if (!record) return;
    await changeSeries(context, raw, record, {
      label: 'series reminders', raises: false, place: 'a change of only the reminders of the whole series', args: () => ({ reminders, replaceReminders }),
      becomes: ({ lines }) => ({ lines, triggers: reminded().triggers }),
    });
  });

  await section('A10. The times of a whole series with one edited and one deleted occurrence', async () => {
    const record = await seriesFor(context, raw, 'time move', { exclude: 3, edit: { n: 2, args: { title: ownTitle } } });
    if (!record) return;
    const dates = ['DTSTART', 'DTEND', 'RECURRENCE-ID', 'EXDATE'];
    await changeSeries(context, raw, record, {
      label: 'series time move', place: 'a time change of the whole series',
      args: ({ lines }) => {
        const later = timeLines(lines, 3 * HOUR);
        return { start: isoOf(keyOf(linesNamed(later, 'DTSTART')[0])), end: isoOf(endKeyOf(later)) };
      },
      becomes: content => withLines(content, line => (dates.includes(nameOf(line)) ? shiftLine(line, 3 * HOUR) : line)),
    });
  });

  await section('A11. The repeat taken off a series whose first occurrence was deleted', async () => {
    const record = await seriesFor(context, raw, 'repeat off', { exclude: 0 });
    if (!record) return;
    const answer = await changeSeries(context, raw, record, {
      label: 'repeat off', place: 'the repeat taken off', args: () => ({ clearFields: ['recurrenceRule'] }),
      becomes: content => withLines(content, line => (['RRULE', 'EXDATE'].includes(nameOf(line)) ? null : line)),
      // The first occurrence alone, which the expansion before did not list.
      listed: series => [contentOf(series)],
    });
    if (answer) measured('repeat off: the tool says the event left is the first occurrence, which had been deleted', yesNo(/first occurrence, which had been deleted/.test(answer.message)));
  });

  await section('A12. A call that changes nothing', async () => {
    const record = await seriesFor(context, raw, 'no change');
    if (!record) return;
    await changeSeries(context, raw, record, {
      label: 'no change', verdict: 'nothing written', raises: false, place: 'no change: the title the series already has', args: () => ({ title: record.title }),
    });
  });
}

// --- app: the same on series the Fastmail web app made, and what ends default reminders

const flagsOf = blocks => `series block ${flagOf(seriesBlock(blocks))}` +
  blocks.filter(block => editedKey(block) !== undefined).map((block, i) => `, edited block ${i + 1} ${flagOf(block)}`).join('');
const alarmsOf = blocks => blocks.map(({ alarms }) =>
  `${alarms.length} (${alarms.filter(alarm => linesNamed(alarm, 'X-JMAP-DEFAULT-ALARM').length).length} marked as the calendar's default)`).join(', ');

function describeFound(label, blocks) {
  const series = seriesBlock(blocks);
  measured(`${label}, as found: edited occurrences stored`, blocks.length - 1);
  measured(`${label}, as found: default-reminders flag`, flagsOf(blocks));
  measured(`${label}, as found: reminders per block`, alarmsOf(blocks));
  measured(`${label}, as found: repeat rule`, prop(series, 'RRULE'));
  const excluded = linesNamed(series.lines, 'EXDATE');
  measured(`${label}, as found: exclusions`, excluded.length
    ? excluded.map(line => `${formOf(line)}, ${valueOf(line).split(',').length} value(s)`).join('; ') : 'none');
}

/** D: what one occurrence's own reminder does to the default reminders of the rest. */
function describeDefaults(label, { key, before, after, shownBefore, shownAfter }) {
  measured(`${label}: default-reminders flag before`, flagsOf(before));
  measured(`${label}: default-reminders flag after`, flagsOf(after));
  measured(`${label}: reminders per stored block, before`, alarmsOf(before));
  measured(`${label}: reminders per stored block, after`, alarmsOf(after));
  const rest = [...shownBefore].filter(([k]) => k !== key);
  const changed = rest.filter(([k, block]) => triggersOf(block).join() !== triggersOf(shownAfter.get(k)).join());
  const count = shown => rest.reduce((sum, [k]) => sum + (shown.get(k)?.alarms.length ?? 0), 0);
  measured(`${label}: other expanded occurrences whose reminders changed`,
    `${changed.length} of ${rest.length} (${count(shownBefore)} reminders on them before, ${count(shownAfter)} after)`);
}

async function runApp(client, calendarUrl, zone) {
  const context = { client, calendarUrl, zone };
  let sawDefaultsEnd = false;
  for (const { title, stepDays, titles, reminders } of [
    { title: 'MCP-146 app weekly', stepDays: 7, titles: between(2, 24), reminders: between(2, 24) },
    { title: 'MCP-146 app daily', stepDays: 1, titles: [1, 2], reminders: [3, 4] },
  ]) {
    const resource = await seriesTitled(calendarUrl, title);
    if (!resource) {
      console.log(`\nSKIP ${JSON.stringify(title)}: no series of that title is in the calendar`);
      continue;
    }
    const blocks = recordBlocks(resource.data);
    await section(`B. ${title}, before any change by this run`, async () => {
      describeFound(title, blocks);
      if (title !== 'MCP-146 app daily') return;
      const start = prop(seriesBlock(blocks), 'DTSTART');
      const excluded = linesNamed(seriesBlock(blocks).lines, 'EXDATE');
      measured(`${title}: an exclusion equals the series' start, value and form`, yesNo(excluded.some(line => line.slice('EXDATE'.length) === start.slice('DTSTART'.length))));
      measured(`${title}: an exclusion names the series' start, in any form`, yesNo(excluded.some(line => keyOf(line) === keyOf(start))));
      const first = wallMs(valueOf(start));
      const shown = await expansionOf(calendarUrl, resource.href, { startMs: first - 2 * DAY, endMs: first + 20 * DAY });
      measured(`${title}: occurrences the server lists, by day counted from the stored start`,
        shown.blocks.map(block => Math.round((wallMs(shownKey(block)) - wallMs(keyOf(start))) / DAY)).sort((a, b) => a - b).join(', '));
      console.log('  (day 0 excluded means the start stayed; days counted from 0 with none excluded mean it moved)');
    });
    await section(`B. ${title}: a title on one occurrence`, () =>
      changeOne(context, { label: `${title}, title`, title, stepDays, occurrences: titles, strict: false, change: retitled }));
    const changed = await section(`B and D. ${title}: the reminders of one occurrence`, () =>
      changeOne(context, { label: `${title}, reminders`, title, stepDays, occurrences: reminders, strict: false, change: reminded }));
    if (changed?.verdict === 'updated') {
      describeDefaults(`${title}, reminders`, changed);
      measured(`${title}, reminders: what the tool said stops following the defaults`,
        /(This occurrence|The series|The event) no longer follows its calendar's default reminders/.exec(changed.message)?.[1] ?? 'nothing');
      sawDefaultsEnd ||= flagOf(seriesBlock(changed.before)) === 'TRUE';
    }
  }
  if (sawDefaultsEnd) return;

  await withRawRecords(calendarUrl, async (raw) => {
    await section('D. By raw write, since no series from the web app still followed the defaults', async () => {
      const frame = FRAMES[0];
      const sent = [...seriesLines(frame, 'default reminders'), DEFAULTS_FLAG];
      const record = await raw.store('defaults', frame.definition, [sent]);
      if (!record) return;
      const stored = await raw.read(record);
      const before = recordBlocks(stored.text);
      const shownBefore = byKey((await raw.expand(record)).blocks);
      // The second occurrence, copied from the stored series as the tool copies one.
      const start = shiftLine(frame.start, 7 * DAY);
      const own = [
        ...seriesBlock(before).lines.filter(line => !['RRULE', 'DTSTART', 'DTEND', 'UID'].includes(nameOf(line))),
        start, shiftLine(frame.end, 7 * DAY), `RECURRENCE-ID${start.slice('DTSTART'.length)}`,
        'BEGIN:VALARM', `UID:${record.uid}-alarm`, 'TRIGGER;RELATED=START:-PT47M', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM',
      ];
      const added = ['BEGIN:VEVENT', `UID:${record.uid}`, ...own, 'END:VEVENT', 'END:VCALENDAR'].join('\r\n');
      const put = await writeRaw('PUT', record.url, stored.text.replace(/END:VCALENDAR\s*$/, () => `${added}\r\n`), { 'If-Match': stored.etag ?? '*' });
      measured('raw, defaults: the write that gives one occurrence its own reminder', accepted(put));
      if (!succeeded(put)) return;
      const after = recordBlocks((await raw.read(record)).text);
      describeDefaults('raw, defaults', { key: keyOf(start), before, after, shownBefore, shownAfter: byKey((await raw.expand(record)).blocks) });
    });
  });
}

// --- raw: facts about writes and expansion, on the probe's own records

const accepted = res => `${succeeded(res) ? 'accepted' : 'refused'}, ${outcomeOf(res)}`;
const DEFAULTS_FLAG = 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE';

async function writeRaw(method, url, body, headers = {}) {
  if (!isMinted(new URL('.', url).href)) throw new Error('refusing a write outside a collection this probe minted');
  if ((SENDS_MAIL || ['raw9', 'seed328', 'seed328b', 'seed328c', 'seed328d', 'seed328e', 'seed328f', 'seed343', 'float328'].includes(MODE)) && body !== undefined) guardPeople(body);
  return dav(method, url, {
    body, headers: { ...(body === undefined ? {} : { 'Content-Type': 'text/calendar; charset=utf-8' }), ...headers, 'Scheduling-Enabled': 'F', 'Schedule-Reply': 'F' },
  });
}

const definitionOf = (tzid, standard, ...more) => ['BEGIN:VTIMEZONE', `TZID:${tzid}`, 'BEGIN:STANDARD', ...standard, 'END:STANDARD', ...more, 'END:VTIMEZONE'];
const RAW_ZONE = 'Australia/Sydney';
const RAW_ZONE_DEFINITION = definitionOf(RAW_ZONE,
  ['DTSTART:19700405T030000', 'RRULE:FREQ=YEARLY;BYMONTH=4;BYDAY=1SU', 'TZOFFSETFROM:+1100', 'TZOFFSETTO:+1000'],
  'BEGIN:DAYLIGHT', 'DTSTART:19701004T020000', 'RRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=1SU', 'TZOFFSETFROM:+1000', 'TZOFFSETTO:+1100', 'END:DAYLIGHT');

// Three weeks out, so that a default reminder cannot fire before the record is removed.
const RAW_DAY = addDays(msDate(Date.now()), 21).replaceAll('-', '');
const RAW_NEXT_DAY = addDays(msDate(Date.now()), 22).replaceAll('-', '');
const FRAMES = [
  { name: 'zoned', start: `DTSTART;TZID=${RAW_ZONE}:${RAW_DAY}T090000`, end: `DTEND;TZID=${RAW_ZONE}:${RAW_DAY}T100000`, definition: RAW_ZONE_DEFINITION },
  { name: 'all-day', start: `DTSTART;VALUE=DATE:${RAW_DAY}`, end: `DTEND;VALUE=DATE:${RAW_NEXT_DAY}`, definition: [] },
  { name: 'UTC', start: `DTSTART:${RAW_DAY}T090000Z`, end: `DTEND:${RAW_DAY}T100000Z`, definition: [] },
];
/** Four occurrences, a week apart unless `frequency` says otherwise. */
const seriesLines = ({ start, end }, title, frequency = 'WEEKLY') =>
  [start, end, `RRULE:FREQ=${frequency};COUNT=4`, `SUMMARY:MCP-146 raw ${title}`];
const exclusionOf = startLine => `EXDATE${startLine.slice('DTSTART'.length)}`;
const RAW_WINDOW = { startMs: wallMs(RAW_DAY) - 3 * DAY, endMs: wallMs(RAW_DAY) + 45 * DAY };
/** The window the one-occurrence tools read around a start: 14 hours either side. */
const aroundKey = key => ({ startMs: wallMs(key) - 14 * 60 * 60 * 1000, endMs: wallMs(key) + ((key.length === 8 ? 24 : 0) + 14) * 60 * 60 * 1000 });

/** Which of a raw series' four occurrences an expansion lists, by number. */
function numbersShown(blocks, startLine, stepDays = 7) {
  const keys = between(0, 3).map(n => keyOf(shiftLine(startLine, n * stepDays * DAY)));
  return blocks.map(block => keys.indexOf(shownKey(block)) + 1 || 'one not of the series').sort().join(', ') || 'none';
}

const recordText = (uid, definition, blocks) => ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//fastmail-mcp//probe//EN', ...definition,
  ...blocks.flatMap(lines => ['BEGIN:VEVENT', `UID:${uid}`, `DTSTAMP:${RUN}`, ...lines, 'END:VEVENT']), 'END:VCALENDAR', ''].join('\r\n');

async function readRecord({ url }) {
  const res = await dav('GET', url);
  if (!succeeded(res)) throw new Error(`GET of a stored record answered ${outcomeOf(res)}`);
  return res;
}

/** Run with a store for the probe's own records, and remove each of them afterwards. */
async function withRawRecords(calendarUrl, run) {
  const urls = [];
  const raw = {
    /** Take a record made another way as one to remove. */
    adopt(url) {
      urls.push(url);
      return { url };
    },
    /** PUT a new record of event blocks; undefined, having said so, when the server refuses it. */
    async store(name, definition, blocks, headers = {}) {
      const uid = `mcp-146-raw-${name}-${RUN}`.toLowerCase();
      const url = new URL(`${uid}.ics`, calendarUrl).href;
      const text = recordText(uid, definition, blocks);
      urls.push(url);
      const put = await writeRaw('PUT', url, text, { 'If-None-Match': '*', ...headers });
      if (!succeeded(put)) {
        measured(`raw, ${name}: the new record`, accepted(put));
        return undefined;
      }
      return { url, uid, text, put };
    },
    read: readRecord,
    expand: ({ url }, window = RAW_WINDOW) => expansionOf(calendarUrl, url, window),
  };
  try {
    await run(raw);
  } finally {
    // Also those never adopted, because the read after their create failed or missed them.
    const found = await rawRecordsLeft(calendarUrl).catch(() => []);
    let refused = 0;
    for (const url of new Set([...urls, ...found])) {
      const res = await writeRaw('DELETE', url).catch(() => undefined);
      if (!res || !(succeeded(res) || res.status === 404)) refused++;
    }
    const left = await rawRecordsLeft(calendarUrl).catch(() => undefined);
    check('the records this phase made to remove are gone', refused === 0 && left?.length === 0,
      `${refused} delete(s) refused, ${left === undefined ? 'and the calendar could not be listed afterwards' : `${left.length} of this run's records left in the calendar`}`);
  }
}

/** The records this run made to remove: by UID, or by the title of any block when this server made them. */
const rawRecordsLeft = async calendarUrl => (await fetchResources(calendarUrl)).filter(({ data }) => recordBlocks(data).some((block) => {
  const [uid, title] = ['UID', 'SUMMARY'].map(name => prop(block, name) ?? '');
  return (uid.startsWith('UID:mcp-146-raw-') && uid.endsWith(RUN.toLowerCase())) || (/^SUMMARY:MCP-146 (raw2|raw6|tool|split|delete1|guests|recv) /.test(title) && title.endsWith(RUN));
})).map(({ href }) => abs(href));

/** Two texts of a record compared: byte for byte, else the property names that differ. */
function compareText(sent, got) {
  if (sent === got) return 'the same text';
  const lines = text => unfold(text).split('\n').filter(Boolean);
  const names = namesDiffering(lines(sent), lines(got));
  return names === 'none' ? 'the same lines, folded or ordered differently' : `differs in ${names}`;
}

async function measureWrites(raw, name, extra) {
  const label = `C, ${name}`;
  const record = await raw.store(`write-${extra.length ? 'flagged' : 'plain'}`, FRAMES[0].definition, [[...seriesLines(FRAMES[0], 'write'), ...extra]]);
  if (!record) return;
  measured(`${label}: the answer to a new record's PUT carries an ETag`, yesNo(record.put.etag));
  const first = await raw.read(record);
  measured(`${label}: a GET straight after returns`, compareText(record.text, first.text));
  measured(`${label}: that GET carries an ETag`, yesNo(first.etag));
  if (!first.etag) return;
  if (record.put.etag) measured(`${label}: the two ETags are equal`, yesNo(record.put.etag === first.etag));

  const changed = first.text.replace(/^SUMMARY:.*$/m, 'SUMMARY:MCP-146 raw write two');
  const second = await writeRaw('PUT', record.url, changed, { 'If-Match': first.etag });
  measured(`${label}: a second PUT with If-Match on the GET's ETag`, `${accepted(second)}, ETag in the answer: ${yesNo(second.etag)}`);
  if (!succeeded(second)) return;
  const held = await raw.read(record);
  measured(`${label}: a GET after it returns`, compareText(changed, held.text));

  // Before the restoring PUT, which may bring the first ETag back with the first text.
  const stale = await writeRaw('PUT', record.url, first.text, { 'If-Match': first.etag });
  measured(`${label}: a PUT with the first, now stale, ETag in If-Match`, accepted(stale));
  if (succeeded(stale) || !held.etag) return;
  const restoring = await writeRaw('PUT', record.url, first.text, { 'If-Match': held.etag });
  measured(`${label}: a PUT of the earlier text with the current ETag`, accepted(restoring));
  const restored = await raw.read(record);
  measured(`${label}: a GET after it, against the earlier text`, compareText(first.text, restored.text));
  measured(`${label}: the first ETag came back with the text`, yesNo(restored.etag === first.etag));
}

async function measureExclusions(raw) {
  for (const frame of FRAMES) {
    const label = `F, start excluded, ${frame.name}`;
    const lines = seriesLines(frame, `start excluded ${frame.name}`);
    const record = await raw.store(`first-${frame.name}`, frame.definition, [lines]);
    if (!record) continue;
    const before = await raw.expand(record);
    const stored = await raw.read(record);
    const exclusion = exclusionOf(frame.start);
    const put = await writeRaw('PUT', record.url, stored.text.replace(/^RRULE:FREQ=WEEKLY;COUNT=4/m, `$&\r\n${exclusion}`), { 'If-Match': stored.etag ?? '*' });
    measured(`${label}: the write`, accepted(put));
    if (!succeeded(put)) continue;
    measured(`${label}: the exclusion is stored as sent`, yesNo(linesNamed(seriesBlock(recordBlocks((await raw.read(record)).text)).lines, 'EXDATE').join() === exclusion));
    const after = await raw.expand(record);
    measured(`${label}: occurrences listed`, `${numbersShown(before.blocks, frame.start)} before, ${numbersShown(after.blocks, frame.start)} after`);
    const later = blocks => blocks.map(block => prop(block, 'RECURRENCE-ID')).filter(Boolean).sort().join();
    measured(`${label}: the later occurrences keep their RECURRENCE-ID lines`,
      later(before.blocks) ? yesNo(later(before.blocks) === later(after.blocks)) : 'none to compare');
    measured(`${label}: a window of 14 hours either side of the start answers`, (await raw.expand(record, aroundKey(keyOf(frame.start)))).answer);
  }

  const [zoned, allDay, utc] = FRAMES;
  const nth = (frame, n) => shiftLine(frame.start, (n - 1) * 7 * DAY);
  const list = `${exclusionOf(nth(zoned, 2))},${valueOf(nth(zoned, 3))}`;
  const forms = [
    ['zoned', zoned, 'occurrence 2, zone and clock', [exclusionOf(nth(zoned, 2))]],
    ['zoned-utc', zoned, 'occurrence 2, as a UTC instant', [`EXDATE:${keyOf(nth(zoned, 2))}`]],
    ['zoned-date', zoned, 'occurrence 2, as a date', [`EXDATE;VALUE=DATE:${valueOf(nth(zoned, 2)).slice(0, 8)}`]],
    ['zoned-list', zoned, 'occurrences 2 and 3, on one line', [list]],
    ['zoned-lines', zoned, 'occurrences 2 and 3, on two lines', [exclusionOf(nth(zoned, 2)), exclusionOf(nth(zoned, 3))]],
    ['all-day', allDay, 'occurrence 2, as a date', [exclusionOf(nth(allDay, 2))]],
    ['utc', utc, 'occurrence 2, as a UTC instant', [exclusionOf(nth(utc, 2))]],
  ];
  for (const [name, frame, what, exclusions] of forms) {
    const record = await raw.store(`form-${name}`, frame.definition, [[...seriesLines(frame, `exclusion ${name}`), ...exclusions]]);
    if (!record) continue;
    measured(`F, exclusion form, ${frame.name} series, ${what}: occurrences listed of 4`, numbersShown((await raw.expand(record)).blocks, frame.start));
  }
}

async function measureZoneDefinition(raw) {
  // Ten hours behind UTC, which none of these zones is. The last is a name no server knows, the
  // control: it shows whether a stored definition is read at all.
  const definition = tzid => definitionOf(tzid, ['DTSTART:19700101T000000', 'TZOFFSETFROM:-1000', 'TZOFFSETTO:-1000']);
  for (const [name, tzid, what] of [
    ['known', 'Pacific/Kiritimati', 'a zone\'s own name'], ['alias', 'Australia/ACT', 'an alias of a zone'], ['unknown', 'Probe/Unlisted', 'an invented name'],
  ]) {
    const start = `DTSTART;TZID=${tzid}:${RAW_DAY}T090000`;
    const record = await raw.store(`zone-${name}`, definition(tzid), [seriesLines({ start, end: start.replace('DTSTART', 'DTEND').replace(/T090000$/, 'T100000') }, `zone ${name}`)]);
    if (!record) continue;
    const label = `F, contradicting definition, ${what} (${tzid})`;
    const stored = /^BEGIN:VTIMEZONE\n[\s\S]*?^END:VTIMEZONE$/m.exec(unfold((await raw.read(record)).text))?.[0].split('\n') ?? [];
    measured(`${label}: properties of the stored definition that differ from the one sent`, namesDiffering(definition(tzid), stored));
    const { answer, blocks } = await raw.expand(record);
    const shown = keyOf(prop(blocks.find(block => prop(block, 'RECURRENCE-ID') === undefined), 'DTSTART'));
    const clock = wallMs(`${RAW_DAY}T090000`);
    const readings = new Map([[utcStamp(clock + 10 * 60 * 60 * 1000), 'the stored definition'], [utcStamp(clock), 'neither: the clock taken as UTC']]);
    if (name !== 'unknown') readings.set(keyOf(start), 'the server\'s own data for that name');
    measured(`${label}: the first occurrence is placed by`, shown === undefined ? `nothing to read, ${answer}` : readings.get(shown) ?? 'something else');
  }
}

async function measureMoves(raw) {
  const zoned = FRAMES[0];
  const editedTo = (from, to) => [
    `RECURRENCE-ID${from.slice('DTSTART'.length)}`, to, `DTEND${shiftLine(to, 60 * 60 * 1000).slice('DTSTART'.length)}`, 'SUMMARY:MCP-146 raw edited',
  ];

  const day = n => shiftLine(zoned.start, (n - 1) * DAY);
  const collision = await raw.store('collision', zoned.definition, [seriesLines(zoned, 'collision', 'DAILY'), editedTo(day(2), day(3))]);
  if (collision) {
    const { blocks } = await raw.expand(collision);
    const there = blocks.filter(block => keyOf(prop(block, 'DTSTART')) === keyOf(day(3)));
    measured('E, occurrence 2 of a daily series moved onto occurrence 3: blocks the expansion lists at that instant', there.length);
    measured('E: they are', there.map(block => (shownKey(block) === keyOf(day(2)) ? 'the moved occurrence 2'
      : shownKey(block) === keyOf(day(3)) ? 'the series\' own occurrence 3' : 'something else')).join(' and ') || 'none');
    measured('E: occurrences listed in all, by original start', numbersShown(blocks, zoned.start, 1));
  }

  const original = shiftLine(zoned.start, 7 * DAY);
  const own = shiftLine(original, 3 * DAY);
  const moved = await raw.store('moved', zoned.definition, [seriesLines(zoned, 'moved'), editedTo(original, own)]);
  if (moved) {
    for (const [where, line] of [['its own start', own], ['its original start', original]]) {
      const { answer, blocks } = await raw.expand(moved, aroundKey(keyOf(line)));
      measured(`F, an occurrence moved three days, a window on ${where}: it is listed`, `${yesNo(blocks.some(block => shownKey(block) === keyOf(original)))} (${answer})`);
    }
  }
}

async function measureSingleRecordExpansion(raw, calendarUrl) {
  const record = await raw.store('single', FRAMES[0].definition, [seriesLines(FRAMES[0], 'single')]);
  if (!record) return;
  const keys = blocks => blocks.map(shownKey).sort().join();
  const usual = await raw.expand(record);
  const range = `start="${utcStamp(RAW_WINDOW.startMs)}" end="${utcStamp(RAW_WINDOW.endMs)}"`;
  const spaces = 'xmlns:c="urn:ietf:params:xml:ns:caldav" xmlns:d="DAV:"';
  const wanted = `<d:prop><d:getetag/><c:calendar-data><c:expand ${range}/></c:calendar-data></d:prop>`;
  const uidQuery = timeRange => `<c:calendar-query ${spaces}>${wanted}<c:filter><c:comp-filter name="VCALENDAR"><c:comp-filter name="VEVENT">${timeRange}` +
    `<c:prop-filter name="UID"><c:text-match match-type="equals">${record.uid}</c:text-match></c:prop-filter></c:comp-filter></c:comp-filter></c:filter></c:calendar-query>`;
  for (const [what, body] of [
    ['a multiget carrying expand', `<c:calendar-multiget ${spaces}>${wanted}<d:href>${escapeXml(new URL(record.url).pathname)}</d:href></c:calendar-multiget>`],
    ['a query filtered to one UID, with a time range', uidQuery(`<c:time-range ${range}/>`)],
    ['a query filtered to one UID, with no time range', uidQuery('')],
  ]) {
    const res = await dav('REPORT', calendarUrl, { body: `<?xml version="1.0" encoding="utf-8"?>\n${body}`, headers: { Depth: '1' } });
    const { answer, blocks } = answerFor(res.text, record.url);
    const expanded = blocks.length > 0 && blocks.every(block => prop(block, 'RRULE') === undefined);
    measured(`F, ${what}`, `HTTP ${res.status}, ${elAll(res.text, 'response').length} record(s) answered, ${answer}, expanded: ${yesNo(expanded)}, ` +
      `the same occurrences as the usual query: ${yesNo(blocks.length > 0 && keys(blocks) === keys(usual.blocks))}`);
  }
}

async function runRaw(calendarUrl) {
  await withRawRecords(calendarUrl, async (raw) => {
    await section('C. A record without the default-reminders flag', () => measureWrites(raw, 'no flag', []));
    await section('C. A record with the default-reminders flag', () => measureWrites(raw, 'flagged', [DEFAULTS_FLAG]));
    await section('E and F. An edited occurrence away from its original start', () => measureMoves(raw));
    await section('F. Exclusions', () => measureExclusions(raw));
    await section('F. A stored time zone definition that contradicts the zone', () => measureZoneDefinition(raw));
    await section('F. Expanding a single record', () => measureSingleRecordExpansion(raw, calendarUrl));
  });
}

// --- raw2 and invite: what was sent beside what a GET then returned

// The values of these, and of the parameters, are the event's own; any other can be one the server
// assigned (X-JMAP-ID, a UID, X-JMAP-ATAG), so only its name is printed.
const SHOWN_PROPERTIES = new Set(['VERSION', 'PRODID', 'CALSCALE', 'METHOD', 'DTSTART', 'DTEND', 'DURATION', 'RRULE', 'EXDATE', 'RECURRENCE-ID',
  'SUMMARY', 'SEQUENCE', 'STATUS', 'TRANSP', 'CLASS', 'ORGANIZER', 'ATTENDEE', 'TRIGGER', 'ACTION', 'DESCRIPTION', 'X-JMAP-USEDEFAULTALERTS', 'X-JMAP-DEFAULT-ALARM', 'SHOW-WITHOUT-TIME']);
const SHOWN_PARAMETERS = new Set(['TZID', 'VALUE', 'PARTSTAT', 'ROLE', 'RSVP', 'CUTYPE', 'RELATED', 'SCHEDULE-AGENT', 'SCHEDULE-STATUS']);

/** A property line fit to print. `people` maps a lower-case address to who it is. */
function shownLine(line, people = new Map()) {
  const [, name, params, value] = /^([\w.-]+)((?:;[\w-]+=(?:"[^"]*"|[^";:])*)*):(.*)$/.exec(line) ?? [];
  if (name === undefined) return `${nameOf(line)}: not printed, a line this probe cannot take apart`;
  const kept = [...params.matchAll(/;([\w-]+)=((?:"[^"]*"|[^";:])*)/g)].map(([, key, given]) =>
    `;${key}=${SHOWN_PARAMETERS.has(key) || (key === 'CN' && /^"?Probe (Organiser|Guest)"?$/.test(given)) ? given.replaceAll('"', '') : '<not printed>'}`).join('');
  if (!SHOWN_PROPERTIES.has(name)) return `${name}${kept}:<not printed>`;
  const shown = ['ORGANIZER', 'ATTENDEE'].includes(name)
    ? people.get(value.replace(/^mailto:/i, '').toLowerCase()) ?? '<another address>' : publishable(value);
  return `${name}${kept}:${shown}`;
}

/** Each property of one component, as sent and as returned. */
function printLines(where, sent, got, people) {
  console.log(`  ${where}`);
  if (!sent.length) console.log('    (not sent: added by the server)');
  if (!got.length) console.log('    (sent, and not returned)');
  for (const name of new Set([...sent, ...got].map(nameOf))) {
    const added = linesNamed(got, name);
    const gone = linesNamed(sent, name).filter((line) => {
      const at = added.indexOf(line);
      if (at === -1) return true;
      added.splice(at, 1);
      console.log(`    sent ${shownLine(line, people)}  |  returned the same`);
      return false;
    });
    for (let i = 0; i < Math.max(gone.length, added.length); i++) {
      console.log(`    sent ${gone[i] === undefined ? 'nothing' : shownLine(gone[i], people)}  |  ` +
        `returned ${added[i] === undefined ? 'nothing' : shownLine(added[i], people)}`);
    }
  }
}

const definitionsOf = data => [...unfold(data).matchAll(/^BEGIN:VTIMEZONE\n[\s\S]*?^END:VTIMEZONE$/gm)].map(([block]) => block.split('\n'));
const calendarLines = data => unfold(data).replace(/^BEGIN:(VTIMEZONE|VEVENT)\n[\s\S]*?^END:\1\n/gm, '')
  .split('\n').filter(line => line && !/^(BEGIN|END):VCALENDAR$/.test(line));

/** Two texts of a record, component by component; time zone definitions are reported apart. */
function printBeside(sent, got, people) {
  printLines('VCALENDAR', calendarLines(sent), calendarLines(got), people);
  const [sentBlocks, gotBlocks] = [recordBlocks(sent), recordBlocks(got)];
  for (const key of new Set([...sentBlocks, ...gotBlocks].map(editedKey))) {
    const [was, is] = [sentBlocks, gotBlocks].map(blocks => blocks.find(block => editedKey(block) === key));
    const where = key === undefined ? 'VEVENT' : 'VEVENT, the edited occurrence';
    printLines(where, was?.lines ?? [], is?.lines ?? [], people);
    for (let i = 0; i < Math.max(was?.alarms.length ?? 0, is?.alarms.length ?? 0); i++) {
      printLines(`${where}: VALARM ${i + 1}`, was?.alarms[i] ?? [], is?.alarms[i] ?? [], people);
    }
  }
}

const etagIn = put => measured('the PUT answer carries an ETag', yesNo(put.etag));

async function measureSuppliedDefinition(raw, name, zone, rule) {
  const start = `DTSTART;TZID=${zone}:${RAW_DAY}T090000`;
  const record = await raw.store(`bare-${name}`, [], [[
    start, `DTEND;TZID=${zone}:${RAW_DAY}T100000`, ...rule, `SUMMARY:MCP-146 raw2 ${name}`,
  ]]);
  if (!record) return;
  etagIn(record.put);
  const { text: got } = await raw.read(record);
  printBeside(record.text, got);
  const definitions = definitionsOf(got);
  measured('sent with no VTIMEZONE; the record returned holds one', definitions.length ? `yes, ${definitions.length}, in full:` : 'no');
  for (const line of definitions.flat()) console.log(`    ${publishable(line)}`);
}

/** A weekly series with no end made through create_calendar_event, on the calendar's default
 *  reminders unless `reminders` says otherwise. */
async function makeWithTool({ client, calendarUrl }, raw, title, more = {}) {
  if (!isMinted(calendarUrl)) throw new Error('refusing a write outside a collection this probe minted');
  const day = isoOf(RAW_DAY);
  const answer = await callTool(client, 'create_calendar_event', {
    calendarId: calendarUrl, title, start: `${day}T09:00:00`, end: `${day}T10:00:00`, timeZone: RAW_ZONE, recurrenceRule: { frequency: 'weekly' }, ...more,
  });
  check(`${title}: created through this server`, !answer.failed, answer.failed ? publishable(answer.message) : '');
  // Looked for even after a failure, which can follow a write that landed.
  const resource = await seriesTitled(calendarUrl, title);
  if (!answer.failed) check(`${title}: found in the calendar`, resource !== undefined, resource ? '' : 'if it is there, `cleanup` removes it');
  return resource && raw.adopt(abs(resource.href));
}

async function measureOwnDefinition(context, raw) {
  const made = await makeWithTool(context, raw, `MCP-146 raw2 definition ${RUN}`, { reminders: [] });
  if (!made) return;
  const own = definitionsOf((await raw.read(made)).text);
  const { start, end } = FRAMES[0];
  // What this server's create path generates for a series with no end: from its start as far as the
  // generator reaches (regenerateVTimezones in src/ical-vtimezone.ts).
  const { generateVTimezone, MAX_VTIMEZONE_SPAN_DAYS, MAX_SPAN_END_MS } = await import('../../dist/vtimezone.js');
  const from = wallMs(keyOf(start));
  const generated = unfold(generateVTimezone(RAW_ZONE, from, Math.min(from + MAX_VTIMEZONE_SPAN_DAYS * DAY, MAX_SPAN_END_MS - 1000), '\r\n', true)).split('\n');
  const asGenerated = own.length === 1 && own[0].join('\n') === generated.join('\n');
  measured('first write, by this server\'s create: the definition stored is the one it generated',
    asGenerated ? `yes, ${generated.length} lines` : `no, already replaced or altered: ${own.length} stored, ` +
      `against ${generated.length} generated lines${own.length === 1 ? `, differing in ${namesDiffering(generated, own[0])}` : ''}; stored, in full:`);
  if (!asGenerated) for (const line of own.flat()) console.log(`    ${publishable(line)}`);
  if (own.length !== 1) return;

  const record = await raw.store('own-definition', own[0], [[start, end, 'RRULE:FREQ=WEEKLY', 'SUMMARY:MCP-146 raw2 own definition']]);
  if (!record) return;
  etagIn(record.put);
  const { text: got } = await raw.read(record);
  printBeside(record.text, got);
  const stored = definitionsOf(got);
  const kept = stored.length === 1 && stored[0].join('\n') === own[0].join('\n');
  measured(`second write, a PUT of a new event with the definition the first write left stored (${asGenerated ? 'this server\'s own' : 'not this server\'s own'}): it is returned as sent`,
    kept ? 'yes' : `no: ${stored.length} definition(s), in full:`);
  if (!kept) for (const line of stored.flat()) console.log(`    ${publishable(line)}`);
}

/** A stored series' text with its second occurrence added as an edited one, which has `more` lines. */
function withEditedOccurrence(stored, more) {
  const series = seriesBlock(recordBlocks(stored));
  const times = timeLines(series.lines, 7 * DAY);
  const added = [
    'BEGIN:VEVENT',
    ...series.lines.filter(line => !['RRULE', 'DTSTART', 'DTEND', 'DURATION', 'X-JMAP-USEDEFAULTALERTS'].includes(nameOf(line))),
    ...times, `RECURRENCE-ID${linesNamed(times, 'DTSTART')[0].slice('DTSTART'.length)}`, ...more,
    'END:VEVENT', 'END:VCALENDAR',
  ].join('\r\n');
  return stored.replace(/END:VCALENDAR\s*$/, () => `${added}\r\n`);
}

async function measureFlagRewrite(context, raw, withHeader) {
  const made = await makeWithTool(context, raw, `MCP-146 raw2 defaults ${withHeader ? 'header' : 'plain'} ${RUN}`);
  if (!made) return;
  const stored = await raw.read(made);
  const before = recordBlocks(stored.text);
  measured('the series as made: default-reminders flag, reminders per block', `${flagsOf(before)}; ${alarmsOf(before)}`);
  const series = seriesBlock(before);
  if (flagOf(series) !== 'TRUE' || !stored.etag) {
    measured('the rest of this case', 'not run: the series does not follow default reminders, or its GET gave no ETag');
    return;
  }

  const sent = withEditedOccurrence(stored.text, ['X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:FALSE',
    'BEGIN:VALARM', `UID:mcp-146-raw2-alarm-${RUN}`, 'TRIGGER;RELATED=START:-PT47M', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM']);
  const put = await writeRaw('PUT', made.url, sent, { 'If-Match': stored.etag, ...(withHeader ? { 'X-Cyrus-rewrite-usedefaultalerts': 'F' } : {}) });
  measured(`the PUT adding an occurrence with its own reminder, ${withHeader ? 'with' : 'without'} the header`, accepted(put));
  if (!succeeded(put)) return;
  etagIn(put);
  const { text: got } = await raw.read(made);
  printBeside(sent, got);
  measured('default-reminders flag, sent', flagsOf(recordBlocks(sent)));
  measured('default-reminders flag, returned', flagsOf(recordBlocks(got)));
  measured('reminders per block, sent', alarmsOf(recordBlocks(sent)));
  measured('reminders per block, returned', alarmsOf(recordBlocks(got)));
}

async function runRaw2(client, calendarUrl) {
  const context = { client, calendarUrl };
  await withRawRecords(calendarUrl, async (raw) => {
    for (const [letter, what, name, zone, rule] of [
      ['a', 'weekly with no end', 'weekly', RAW_ZONE, ['RRULE:FREQ=WEEKLY']],
      ['b', 'weekly, four times', 'count', RAW_ZONE, ['RRULE:FREQ=WEEKLY;COUNT=4']],
      ['c', 'not repeating', 'single', RAW_ZONE, []],
      ['d', 'weekly with no end', 'new-york', 'America/New_York', ['RRULE:FREQ=WEEKLY']],
      ['e', 'weekly with no end', 'hong-kong', 'Asia/Hong_Kong', ['RRULE:FREQ=WEEKLY']],
    ]) await section(`1${letter}. No definition sent: ${what}, ${zone}`, () => measureSuppliedDefinition(raw, name, zone, rule));
    await section('1f. This server\'s own generated definition sent', () => measureOwnDefinition(context, raw));
    await section('2. Default reminders, with X-Cyrus-rewrite-usedefaultalerts: F', () => measureFlagRewrite(context, raw, true));
    await section('2. Default reminders, without the header', () => measureFlagRewrite(context, raw, false));
  });
}

const INVITE_DOMAIN = 'probe.invalid';
const inviteAddress = (who, name) => `mcp146-${who}-${name}-${RUN}@${INVITE_DOMAIN}`.toLowerCase();
/** The people of an invitation to this account (`me`, a mailto: URI), with its answer. */
const inviteLines = (name, me, sequence, answer = 'NEEDS-ACTION') => [
  `SEQUENCE:${sequence}`,
  `ORGANIZER;CN=Probe Organiser:mailto:${inviteAddress('org', name)}`,
  `ATTENDEE;CN=Probe Organiser;PARTSTAT=ACCEPTED;ROLE=CHAIR:mailto:${inviteAddress('org', name)}`,
  `ATTENDEE;CN=Probe Guest;PARTSTAT=NEEDS-ACTION;RSVP=TRUE;ROLE=REQ-PARTICIPANT:mailto:${inviteAddress('guest', name)}`,
  `ATTENDEE;PARTSTAT=${answer};RSVP=${answer === 'NEEDS-ACTION' ? 'TRUE' : 'FALSE'};ROLE=REQ-PARTICIPANT:${me}`,
];
/** The event blocks of a weekly invitation of 8 whose 5th occurrence the organiser moved two hours:
 *  the series' first change, which raises the number of every block. */
const movedInvite = (name, title, first, me, answer) => {
  const people = inviteLines(name, me, 1, answer);
  const fifth = addDays(first, 28);
  return [
    [onDay('DTSTART', first), onDay('DTEND', first, '10:00'), 'RRULE:FREQ=WEEKLY;COUNT=8', `SUMMARY:${title}`, ...people],
    [onDay('RECURRENCE-ID', fifth), onDay('DTSTART', fifth, '11:00'), onDay('DTEND', fifth, '12:00'), `SUMMARY:${title}`, ...people],
  ];
};

/** The two invitations, each a list of event blocks. The organiser is never this account, which
 *  would make the server treat the guests as this account's to invite. */
async function runInvite(calendarUrl) {
  const me = await ownAddress();
  const { start, end, definition } = FRAMES[0];
  const on = (line, week) => shiftLine(line, week * 7 * DAY);
  for (const [name, title, ownLines, edited] of [
    ['weekly', 'mcp-146 invite weekly', [], false],
    ['edited', 'mcp-146 invite edited', [exclusionOf(on(start, 1))], true],
  ]) {
    await section(title, async () => {
      if (await seriesTitled(calendarUrl, title)) {
        check(`${title}: not in the calendar yet`, false, 'one is there from an earlier run; nothing was written');
        return;
      }
      const people = new Map([[inviteAddress('org', name), '<organiser>'], [inviteAddress('guest', name), '<other guest>'],
        [me.replace(/^mailto:/i, '').toLowerCase(), '<this account>']]);
      const guests = inviteLines(name, me, 0);
      const blocks = [[start, end, 'RRULE:FREQ=WEEKLY', ...ownLines, `SUMMARY:${title}`, ...guests]];
      if (edited) blocks.push([`RECURRENCE-ID${on(start, 2).slice('DTSTART'.length)}`, on(start, 2), on(end, 2), `SUMMARY:${title}, one occurrence`, ...guests]);

      const uid = `mcp-146-invite-${name}-${RUN}`.toLowerCase();
      const url = new URL(`${uid}.ics`, calendarUrl).href;
      const sent = recordText(uid, definition, blocks);
      const put = await writeRaw('PUT', url, sent, { 'If-None-Match': '*' });
      check(`${title}: stored`, succeeded(put), outcomeOf(put));
      if (!succeeded(put)) return;
      etagIn(put);
      const got = await dav('GET', url);
      if (!succeeded(got)) throw new Error(`GET of a record just written answered ${outcomeOf(got)}`);
      printBeside(sent, got.text, people);
      const definitions = definitionsOf(got.text);
      measured('the time zone definition returned is the one sent', yesNo(definitions.length === 1 && definitions[0].join('\n') === definition.join('\n')));
      const first = valueOf(start);
      console.log(`\nLook for in the client: ${humanDate(isoOf(first.slice(0, 8)))}, 09:00 to 10:00 in ${RAW_ZONE}, then weekly with no end` +
        (edited ? '; nothing in the second week, and another title in the third' : ''));
    });
  }
  console.log('\nThe invitations are LEFT IN PLACE. Do NOT answer or delete them, or delete this calendar, in the web');
  console.log('app: that mails the organiser. This removes them, with everything else. It is expected to send no');
  console.log('mail, as this phase is; neither was measured for a repeating invitation:');
  printCleanupCommand();
}

/** Three invitations a person answers differently, then deletes occurrences of. Each ends before
 *  daylight saving does, so every occurrence shows at the same time. */
async function runInvite3(calendarUrl) {
  const me = await ownAddress();
  const found = (await fetchResources(calendarUrl)).map(({ data }) => titleOf(seriesBlock(recordBlocks(data))));
  const startedAt = new Date().toISOString();
  for (const [letter, what, first] of [['A', 'unanswered', '2027-02-02'], ['B', 'to accept', '2027-02-03'], ['C', 'to decline', '2027-02-04']]) {
    const title = `MCP-146 inv3 ${letter} ${what} ${RUN}`;
    await section(title, async () => {
      if (found.some(other => other.startsWith(`MCP-146 inv3 ${letter} `))) {
        check(`${letter}: not in the calendar yet`, false, 'one is there from an earlier run; nothing was written');
        return;
      }
      const [second, fifth] = [1, 4].map(weeks => addDays(first, 7 * weeks));
      const uid = `mcp-146-invite3-${letter}-${RUN}`.toLowerCase();
      const url = new URL(`${uid}.ics`, calendarUrl).href;
      const put = await writeRaw('PUT', url, recordText(uid, RAW_ZONE_DEFINITION, movedInvite(`inv3-${letter}`, title, first, me)), { 'If-None-Match': '*' });
      check(`${letter}: stored`, succeeded(put), outcomeOf(put));
      if (!succeeded(put)) return;
      const got = await dav('GET', url);
      if (!succeeded(got)) throw new Error(`GET of a record just written answered ${outcomeOf(got)}`);
      const blocks = recordBlocks(got.text);
      measured('event blocks', blocks.length);
      measured('rule', linesNamed(seriesBlock(blocks)?.lines ?? [], 'RRULE').map(line => shownLine(line)).join(' and ') || 'none');
      console.log(`  2nd occurrence: ${humanDate(second)}, 09:00 to 10:00 in ${RAW_ZONE}`);
      console.log(`  5th occurrence: ${humanDate(fifth)}, 11:00 to 12:00 in ${RAW_ZONE}, moved from 09:00`);
    });
  }
  console.log('\nThe invitations are LEFT IN PLACE. Do not delete one whole, or this calendar, in the web app. To read');
  console.log('what was mailed, with this prefix as spelled:');
  console.log(`  ${SCRIPT} mail ${startedAt} "MCP-146 inv3 "`);
  console.log('To remove them, with everything else in the calendar, mailing nobody:');
  printCleanupCommand();
}

// --- raw3: a start daylight saving skips, and a zoneless time in an all-day series

const NEW_YORK = 'America/New_York';
const NEW_YORK_DEFINITION = definitionOf(NEW_YORK,
  ['DTSTART:20071104T020000', 'RRULE:FREQ=YEARLY;BYMONTH=11;BYDAY=1SU', 'TZOFFSETFROM:-0400', 'TZOFFSETTO:-0500'],
  'BEGIN:DAYLIGHT', 'DTSTART:20070311T020000', 'RRULE:FREQ=YEARLY;BYMONTH=3;BYDAY=2SU', 'TZOFFSETFROM:-0500', 'TZOFFSETTO:-0400', 'END:DAYLIGHT');
const daysFrom = (from, to) => ({ startMs: dateMs(from), endMs: dateMs(to) });
const timesOf = block => ['DTSTART', 'DTEND', 'DURATION', 'RECURRENCE-ID']
  .flatMap(name => linesNamed(block?.lines ?? [], name)).map(line => shownLine(line)).join('  ') || 'nothing';
const inOrder = blocks => blocks.slice().sort((a, b) => (keyOf(prop(a, 'DTSTART')) ?? '').localeCompare(keyOf(prop(b, 'DTSTART')) ?? ''));

/** `expected` holds each occurrence's start in UTC; one with no `what` is reported, never failed. */
async function measureSkippedStart(raw, name, start, window, expected) {
  const record = await raw.store(name, NEW_YORK_DEFINITION, [[
    `DTSTART;TZID=${NEW_YORK}:${start}`, 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;COUNT=3', `SUMMARY:MCP-146 raw3 ${name}`,
  ]]);
  if (!record) return;
  measured('sent', `DTSTART;TZID=${NEW_YORK}:${start}`);
  measured('stored', timesOf(seriesBlock(recordBlocks((await raw.read(record)).text))));
  const { answer, blocks } = await raw.expand(record, window);
  measured('the server\'s expansion', answer);
  const listed = inOrder(blocks);
  listed.forEach((block, i) => console.log(`  ${i + 1}: ${timesOf(block)}`));
  check('three occurrences are listed', listed.length === 3, `${listed.length}`);
  expected.forEach(({ utc, what }, i) => {
    const got = keyOf(prop(listed[i], 'DTSTART'));
    const label = `occurrence ${i + 1} starts at ${utc}, as this server reads it`;
    if (what) check(`${label} (${what})`, got === utc, `got ${got ?? 'none'}`);
    else measured(`${label} (a later start the zone skips)`, `${yesNo(got === utc)}, got ${got ?? 'none'}`);
  });
}

/** What this server's own read gives for an event; `all-day` is read off a start with no clock,
 *  which is how it says so. */
const readFields = event => ['title', 'start', 'end', 'recurrenceId', 'floating', 'endFloating', 'unreadable', 'malformedStructure']
  .filter(name => event[name] !== undefined).map(name => `${name} ${publishable(event[name])}`).join(', ') +
  `, all-day: ${event.start === undefined ? 'no start given' : yesNo(/^\d{4}-\d\d-\d\d$/.test(event.start))}`;

async function measureZonelessTime({ client, calendarUrl }, raw) {
  // The edited occurrence as the web app stores it: "Editing a whole series" in
  // docs/fastmail-action-availability.md.
  const record = await raw.store('zoneless', [], [
    ['DTSTART;VALUE=DATE:20270201', 'DURATION:P1D', 'RRULE:FREQ=WEEKLY;COUNT=4', 'TRANSP:TRANSPARENT', 'SUMMARY:MCP-146 raw3 all-day'],
    ['DTSTART:20270208T123000', 'RECURRENCE-ID;VALUE=DATE:20270208', 'DURATION:P1D', 'SHOW-WITHOUT-TIME;VALUE=BOOLEAN:TRUE', 'TRANSP:TRANSPARENT',
      'SUMMARY:MCP-146 raw3 zoneless'],
  ]);
  if (!record) return;
  measured('the PUT', accepted(record.put));
  printBeside(record.text, (await raw.read(record)).text);

  const flag = block => linesNamed(block.lines, 'SHOW-WITHOUT-TIME').map(line => shownLine(line)).join(' ') || 'no SHOW-WITHOUT-TIME';
  for (const [what, from, to] of [
    ['2027-02-07 to 2027-02-10', '2027-02-07', '2027-02-10'], ['the whole series, the control for an empty answer', '2027-01-31', '2027-02-24'],
  ]) {
    const { answer, blocks } = await raw.expand(record, daysFrom(from, to));
    measured(`the server's expansion, ${what}`, answer);
    for (const block of inOrder(blocks)) console.log(`  ${timesOf(block)}  ${flag(block)}`);
  }

  for (const [occurrence, what] of [['2027-02-08', 'the edited occurrence'], ['2027-02-15', 'an unedited one, the control']]) {
    const answer = await callTool(client, 'get_calendar_event', { eventId: record.url, occurrence });
    measured(`get_calendar_event, occurrence ${occurrence}, ${what}`, answer.failed ? `refused: ${publishable(answer.message)}` : readFields(jsonOf(answer.message)));

    // One day at a time: the calendar holds other series, and a list is cut at its limit.
    const list = await callTool(client, 'list_calendar_events', { calendarId: calendarUrl, startDate: occurrence, endDate: occurrence, limit: 100 });
    const label = `list_calendar_events on ${occurrence}, rows of this series`;
    if (list.failed) {
      measured(label, `refused: ${publishable(list.message)}`);
      continue;
    }
    const rows = (/"title"/.test(list.message) ? [jsonOf(list.message)].flat() : []).filter(row => String(row.title).startsWith('MCP-146 raw3 '));
    measured(label, `${rows.length}`);
    for (const row of rows) console.log(`  ${readFields(row)}`);
  }
}

async function runRaw3(client, calendarUrl) {
  await withRawRecords(calendarUrl, async (raw) => {
    await section('1. A weekly series whose first start is a time the zone skips', () =>
      measureSkippedStart(raw, 'skipped', '20270314T023000', daysFrom('2027-03-13', '2027-03-29'), [
        { utc: '20270314T073000Z', what: 'the skipped start' }, { utc: '20270321T063000Z', what: 'a real time' }, { utc: '20270328T063000Z', what: 'a real time' },
      ]));
    await section('1. Control: the same series from a week earlier, a real time', () =>
      measureSkippedStart(raw, 'skipped-second', '20270307T023000', daysFrom('2027-03-06', '2027-03-22'), [
        { utc: '20270307T073000Z', what: 'a real time' }, { utc: '20270314T073000Z' }, { utc: '20270321T063000Z', what: 'a real time' },
      ]));
    await section('2. An all-day series with an edited occurrence stored as a time with no zone', () => measureZonelessTime({ client, calendarUrl }, raw));
  });
}

// --- raw4: a return to the default reminders, and a rule that ends before its series starts

const KEEP_FLAG = { 'X-Cyrus-rewrite-usedefaultalerts': 'F' };
const FLAG_OFF = 'X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:FALSE';
const headerWord = withHeader => (withHeader ? 'with the header' : 'without the header');
const popUp = (minutes, name) => ['BEGIN:VALARM', `UID:mcp-146-${name}-${RUN}`, `TRIGGER;RELATED=START:-PT${minutes}M`, 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM'];

/** A block's flag, its alarms, and whether the reminder the probe gave is among them. A default
 *  alarm's own offset is the account's setting, so it is not printed. */
const remindersOn = (block, minutes) => (block === undefined ? 'no such block' : `flag ${flagOf(block)}, ${block.alarms.length} alarm(s), ` +
  `${defaultAlarms(block)} marked as the calendar's default, the ${minutes}-minute one: ${yesNo(triggersOf(block).includes(`-PT${minutes}M`))}`);

/** The same of the stored blocks and of the four occurrences listed, those that agree on one line. */
async function printReminders(raw, record, label, minutes, edited) {
  const what = key => (edited === undefined ? '' : key === edited ? 'the edited occurrence: ' : 'the series\' own: ');
  for (const block of recordBlocks((await raw.read(record)).text)) measured(`${label}, stored`, what(editedKey(block)) + remindersOn(block, minutes));
  const counts = new Map();
  const { answer, blocks } = await raw.expand(record);
  for (const block of blocks) {
    const said = what(shownKey(block)) + remindersOn(block, minutes);
    counts.set(said, (counts.get(said) ?? 0) + 1);
  }
  if (!counts.size) measured(`${label}, listed by the server's expansion`, `nothing, ${answer}`);
  for (const [said, count] of counts) measured(`${label}, listed by the server's expansion, ${count} occurrence(s)`, said);
}

async function measureNewOnDefaults(raw) {
  const record = await raw.store('new-defaults', FRAMES[0].definition, [[...seriesLines(FRAMES[0], '4 new on defaults'), DEFAULTS_FLAG]]);
  if (record) await printReminders(raw, record, 'a new series sent with the flag TRUE and no alarm', 47);
}

/** `flagLine` is the first record's, or undefined for none; `keepsAlarm` leaves the old alarm in the second write. */
async function measureReturn(raw, name, { flagLine, keepsAlarm, withHeader }) {
  const record = await raw.store(`return-${name}-${withHeader ? 'header' : 'plain'}`, FRAMES[0].definition,
    [[...seriesLines(FRAMES[0], `4 return ${name}`), ...(flagLine ? [flagLine] : []), ...popUp(47, 'raw4-own')]]);
  if (!record) return;
  const label = headerWord(withHeader);
  await printReminders(raw, record, `${label}: before`, 47);
  const stored = await raw.read(record);
  const sent = unfold(stored.text).replace(/^BEGIN:VEVENT\n[\s\S]*?^END:VEVENT$/m, (event) => {
    const unflagged = event.replace(/^X-JMAP-USEDEFAULTALERTS[;:].*\n/gm, '');
    return (keepsAlarm ? unflagged : unflagged.replace(/^BEGIN:VALARM\n[\s\S]*?^END:VALARM\n/gm, ''))
      .replace('BEGIN:VEVENT\n', `BEGIN:VEVENT\n${DEFAULTS_FLAG}\n`);
  }).replace(/\n/g, '\r\n');
  measured(`${label}: sent`, remindersOn(seriesBlock(recordBlocks(sent)), 47));
  const put = await writeRaw('PUT', record.url, sent, { 'If-Match': stored.etag ?? '*', ...(withHeader ? KEEP_FLAG : {}) });
  measured(`${label}: the PUT`, accepted(put));
  if (succeeded(put)) await printReminders(raw, record, `${label}: after`, 47);
}

async function measureNewWithOwnReminder(raw, withHeader) {
  const { start, end, definition } = FRAMES[0];
  const own = shiftLine(start, 7 * DAY);
  const label = headerWord(withHeader);
  const record = await raw.store(`split-${withHeader ? 'header' : 'plain'}`, definition, [
    [...seriesLines(FRAMES[0], '4 split'), DEFAULTS_FLAG],
    [own, shiftLine(end, 7 * DAY), `RECURRENCE-ID${own.slice('DTSTART'.length)}`, 'SUMMARY:MCP-146 raw 4 split', FLAG_OFF, ...popUp(37, 'raw4-split')],
  ], withHeader ? KEEP_FLAG : {});
  if (!record) return;
  for (const block of recordBlocks(record.text)) {
    measured(`${label}: sent`, `${editedKey(block) ? 'the edited occurrence' : 'the series\' own'}: ${remindersOn(block, 37)}`);
  }
  measured(`${label}: the PUT`, accepted(record.put));
  await printReminders(raw, record, label, 37, keyOf(own));
}

// The series starts on 2027-03-10. A rule that ended with the series' fourth occurrence before a
// move from 2027-01-27 ends on 2027-02-17.
const LATE_START = `DTSTART;TZID=${RAW_ZONE}:20270310T090000`;
const onDay = (name, date, clock = '09:00') => `${name};TZID=${RAW_ZONE}:${date.replaceAll('-', '')}T${clock.replace(':', '')}00`;
const untilDay = date => `RRULE:FREQ=WEEKLY;UNTIL=${keyOf(onDay('DTSTART', date))}`;
const [LATE_FROM, LATE_TO] = ['2027-01-20', '2027-04-10'];

/** A refused read gives its reason after a colon, so its whole first sentence is kept. */
const firstSentence = message => publishable(message).split(/\.(?:\s|$)/)[0];

/** This server's list rows of one title, read page by page since the calendar holds other series. */
async function rowsTitled({ client, calendarUrl }, prefix) {
  const PAGE = 100;
  const rows = [];
  for (let position = 0; ; position += PAGE) {
    const answer = await callTool(client, 'list_calendar_events', { calendarId: calendarUrl, startDate: LATE_FROM, endDate: LATE_TO, limit: PAGE, position });
    if (answer.failed) return { refused: firstSentence(answer.message) };
    const page = /"title"/.test(answer.message) ? [jsonOf(answer.message)].flat() : [];
    rows.push(...page.filter(row => String(row.title).startsWith(prefix)));
    if (page.length < PAGE) return { rows };
  }
}

async function measureLateStart(context, raw, name, { until, excluded, edited }) {
  const title = `MCP-146 raw4 ${name}`;
  const record = await raw.store(name, RAW_ZONE_DEFINITION, [
    [LATE_START, 'DURATION:PT1H', untilDay(until), ...(excluded ? [onDay('EXDATE', excluded)] : []), `SUMMARY:${title}`],
    ...(edited ? [[onDay('DTSTART', edited), 'DURATION:PT1H', onDay('RECURRENCE-ID', edited), `SUMMARY:${title} edited`]] : []),
  ]);
  if (!record) return;
  try {
    measured('the PUT', accepted(record.put));
    measured('a GET returns', compareText(record.text, (await raw.read(record)).text));

    const { answer, blocks } = await raw.expand(record, daysFrom(LATE_FROM, LATE_TO));
    measured(`the server's expansion, ${LATE_FROM} to ${LATE_TO}`, `${answer}, ${blocks.filter(block => prop(block, 'SUMMARY') === `SUMMARY:${title} edited`).length} with the edited title`);
    for (const block of inOrder(blocks)) console.log(`  ${timesOf(block)}  ${shownLine(prop(block, 'SUMMARY') ?? 'SUMMARY:(none)')}`);

    const { rows, refused } = await rowsTitled(context, title);
    measured(`list_calendar_events, ${LATE_FROM} to ${LATE_TO}, rows of this series`, refused === undefined ? `${rows.length}` : `refused: ${refused}`);
    for (const row of rows ?? []) console.log(`  ${readFields(row)}`);

    for (const [what, occurrence] of [
      ['the bare id', undefined], ['the occurrence at its start', keyOf(LATE_START)], ...(edited ? [['the edited occurrence', keyOf(onDay('DTSTART', edited))]] : []),
    ]) {
      const read = await callTool(context.client, 'get_calendar_event', { eventId: record.url, ...(occurrence ? { occurrence: isoOf(occurrence) } : {}) });
      measured(`get_calendar_event, ${what}`, read.failed ? `refused: ${firstSentence(read.message)}` : readFields(jsonOf(read.message)));
    }
  } finally {
    // Now, not only at the end of the phase: a listing that one record makes fail would fail for the next.
    await writeRaw('DELETE', record.url).catch(() => undefined);
  }
}

async function runRaw4(client, calendarUrl) {
  const context = { client, calendarUrl };
  await withRawRecords(calendarUrl, async (raw) => {
    await section('A. Control: a new series on the default reminders, which shows this calendar has one', () => measureNewOnDefaults(raw));
    for (const [name, what, flagLine, keepsAlarm] of [
      ['false', 'the flag FALSE before; its alarm removed and the flag sent TRUE', FLAG_OFF, false],
      ['absent', 'no flag before; its alarm removed and the flag sent TRUE', undefined, false],
      ['kept', 'the flag FALSE before; its alarm left and the flag sent TRUE', FLAG_OFF, true],
    ]) {
      await section(`A. A series with its own reminder, ${what}`, async () => {
        if (!keepsAlarm) console.log('Recorded in docs/fastmail-action-availability.md for a single event, without the header: such a write left no alarm at all.');
        for (const withHeader of [true, false]) await measureReturn(raw, name, { flagLine, keepsAlarm, withHeader });
      });
    }
    await section('B. A new record: the series on the default reminders, one edited occurrence with its own', async () => {
      for (const withHeader of [true, false]) await measureNewWithOwnReminder(raw, withHeader);
    });
    for (const [what, name, dates] of [
      ['Control: a rule ending three weeks after the start', 'end-control', { until: '2027-03-31' }],
      ['A rule ending three weeks before the start', 'end-bare', { until: '2027-02-17' }],
      ['The same, with an exclusion and an edited occurrence dated before the rule\'s end', 'end-early', { until: '2027-02-17', excluded: '2027-02-03', edited: '2027-02-10' }],
      ['The same, with the two moved as far as the start was, so past the rule\'s end', 'end-moved', { until: '2027-02-17', excluded: '2027-03-17', edited: '2027-03-24' }],
    ]) await section(`C. ${what}`, () => measureLateStart(context, raw, name, dates));
  });
}

// --- raw5: which occurrences the expansion lists where two share a start, or one falls before its series

const wholeDay = (name, date) => `${name};VALUE=DATE:${date.replaceAll('-', '')}`;
/** What an expansion can give for a start, and the words for it: how the server returns an all-day
 *  edited occurrence of a timed series is not recorded, so a date is looked for as a date-time too. */
function startForms(start) {
  const key = keyOf(start);
  if (key.length > 8) return new Map([[key, 'a date-time']]);
  return new Map([[key, 'a date'], [`${key}T000000Z`, 'a date-time, midnight UTC'], [`${key}T000000`, 'a date-time with no zone, midnight'],
    [keyOf(`DTSTART;TZID=${RAW_ZONE}:${key}T000000`), 'a date-time, midnight in Sydney']]);
}

/**
 * Store one series with its edited occurrences, in the order given, and print what a GET holds and
 * what the expansion lists. `edits` holds each edited occurrence's word for its title and its lines;
 * `asks`, what to look for in the expansion: a label, that word (none for the series' own) and the start.
 */
async function measureListing(raw, name, { series, edits, window, asks }) {
  const title = `MCP-146 raw5 ${name}`;
  const titled = word => `SUMMARY:${title}${word ? ` ${word}` : ''}`;
  const record = await raw.store(name, RAW_ZONE_DEFINITION, [[...series, titled()], ...edits.map(([word, ...lines]) => [...lines, titled(word)])]);
  if (!record) return;
  try {
    measured('the PUT', accepted(record.put));
    const { text: got } = await raw.read(record);
    const stored = recordBlocks(got);
    measured(`a GET holds, of ${edits.length + 1} event blocks sent`, `${stored.length}: ${compareText(record.text, got)}`);
    for (const block of stored) console.log(`  ${timesOf(block)}  ${shownLine(prop(block, 'SUMMARY') ?? 'SUMMARY:(none)')}`);

    const { answer, blocks } = await raw.expand(record, daysFrom(...window));
    measured(`the server's expansion, ${window.join(' to ')}`, answer);
    for (const block of inOrder(blocks)) console.log(`  ${timesOf(block)}  ${shownLine(prop(block, 'SUMMARY') ?? 'SUMMARY:(none)')}`);
    // Only an answer that holds this record's data can say an occurrence is not in it.
    const isRead = /^a response with \d+ event/.test(answer);
    for (const [label, word, start] of asks) {
      const forms = startForms(start);
      const form = blocks.filter(block => prop(block, 'SUMMARY') === titled(word)).map(block => forms.get(keyOf(prop(block, 'DTSTART')))).find(Boolean);
      measured(`listed: ${label}`, isRead ? yesNo(form) : `not measured, ${answer}`);
      if (isRead && forms.size > 1) measured(`its start came back as`, form ?? 'none of the forms looked for');
    }
  } finally {
    // What this leaves, the end of the phase removes and reports.
    await writeRaw('DELETE', record.url).catch(() => undefined);
  }
}

async function runRaw5(calendarUrl) {
  await withRawRecords(calendarUrl, async (raw) => {
    // Sydney is eleven hours ahead of UTC on every date used here.
    for (const [what, name, clock] of [
      ['at 11:00 in Sydney, midnight UTC', 'allday-midnight', '11:00'], ['at 12:00 in Sydney (the control)','allday-later', '12:00'],
    ]) {
      const to = onDay('DTSTART', '2027-02-17', clock);
      await section(`A. An all-day weekly series, the occurrence of 2027-02-10 moved to 2027-02-17, ${what}`, () => measureListing(raw, name, {
        series: [wholeDay('DTSTART', '2027-02-03'), 'DURATION:P1D', 'RRULE:FREQ=WEEKLY;COUNT=4'],
        edits: [['edited', to, 'DURATION:PT1H', wholeDay('RECURRENCE-ID', '2027-02-10')]],
        window: ['2027-01-31', '2027-03-03'],
        asks: [['the edited occurrence at its own start', 'edited', to], ['the series\' own all-day occurrence of 2027-02-17', undefined, wholeDay('DTSTART', '2027-02-17')]],
      }));
    }
    for (const [what, name, clock] of [
      ['at 11:00 in Sydney, midnight UTC', 'timed-midnight', '11:00'], ['at 09:00 in Sydney (the control)','timed-earlier', '09:00'],
    ]) {
      const to = wholeDay('DTSTART', '2027-02-12');
      await section(`A. A daily series ${what}, the occurrence of 2027-02-10 made all-day on 2027-02-12`, () => measureListing(raw, name, {
        series: [onDay('DTSTART', '2027-02-08', clock), 'DURATION:PT1H', 'RRULE:FREQ=DAILY;COUNT=7'],
        edits: [['edited', to, 'DURATION:P1D', onDay('RECURRENCE-ID', '2027-02-10', clock)]],
        window: ['2027-02-05', '2027-02-18'],
        asks: [['the edited occurrence at its own start', 'edited', to], [`the series' own occurrence of 2027-02-12 at ${clock}`, undefined, onDay('DTSTART', '2027-02-12', clock)]],
      }));
    }

    for (const [what, name, clock] of [['at 10:00, the start Y left', 'vacated', '10:00'], ['at 12:00 (the control)', 'elsewhere', '12:00']]) {
      const [toX, toY] = [clock, '14:00'].map(time => onDay('DTSTART', '2027-02-12', time));
      const x = ['X', toX, 'DURATION:PT1H', onDay('RECURRENCE-ID', '2027-02-10', '10:00')];
      const y = ['Y', toY, 'DURATION:PT1H', onDay('RECURRENCE-ID', '2027-02-12', '10:00')];
      for (const [order, edits] of [['x-first', [x, y]], ['y-first', [y, x]]]) {
        await section(`B. A daily series at 10:00, the occurrence of 2027-02-12 moved to 14:00 (Y) and that of 2027-02-10 to 2027-02-12 (X) ${what}; ${order[0].toUpperCase()} stored first`,
          () => measureListing(raw, `${name}-${order}`, {
            series: [onDay('DTSTART', '2027-02-08', '10:00'), 'DURATION:PT1H', 'RRULE:FREQ=DAILY;COUNT=7'],
            edits, window: ['2027-02-05', '2027-02-18'],
            asks: [[`X, on 2027-02-12 at ${clock}`, 'X', toX], ['Y, on 2027-02-12 at 14:00', 'Y', toY]],
          }));
      }
    }

    for (const [what, name, to] of [
      ['moved to 2027-02-12 at 15:30, before the start', 'start-before', onDay('DTSTART', '2027-02-12', '15:30')],
      ['left at its own time, after the start (the control)','start-after', onDay('DTSTART', '2027-03-17')],
    ]) {
      await section(`C. A weekly series from 2027-03-10 whose rule ends on 2027-02-17, the edited occurrence of 2027-03-17 ${what}`, () => measureListing(raw, name, {
        series: [LATE_START, 'DURATION:PT1H', untilDay('2027-02-17')],
        edits: [['edited', to, 'DURATION:PT1H', onDay('RECURRENCE-ID', '2027-03-17')]],
        window: [LATE_FROM, LATE_TO],
        asks: [['the edited occurrence at its own start', 'edited', to], ['the series\' first occurrence, on 2027-03-10', undefined, LATE_START]],
      }));
    }
  });
}

// --- raw6: a windowed listing that ends early in a day, and an edited occurrence named after a skipped hour

const RAW6 = 'MCP-146 raw6';
const RAW6_ZONES = ['Pacific/Kiritimati', 'Australia/Sydney'];
const SECOND = 1000;
/** An all-day weekly series of four from 2027-02-03, each of `edits` a word for its title, the date it stands for and its start. */
const untimedSeries = (name, edits) => [
  [wholeDay('DTSTART', '2027-02-03'), 'DURATION:P1D', 'RRULE:FREQ=WEEKLY;COUNT=4', 'TRANSP:TRANSPARENT', `SUMMARY:${RAW6} ${name}`],
  ...edits.map(([word, date, start]) => [start, wholeDay('RECURRENCE-ID', date), 'DURATION:P1D',
    ...(formOf(start) === 'floating' ? ['SHOW-WITHOUT-TIME;VALUE=BOOLEAN:TRUE'] : []), 'TRANSP:TRANSPARENT', `SUMMARY:${RAW6} ${name} ${word}`]),
];
const titledLines = blocks => blocks.map(block => `  ${timesOf(block)}  ${shownLine(prop(block, 'SUMMARY') ?? 'SUMMARY:(none)')}`).join('\n');

/** This server's rows of one record between two instants, or undefined when the read cannot say what it lists. */
async function rowsBetween(client, calendarUrl, name, { startMs, endMs }) {
  const [startDate, endDate] = [startMs, endMs].map(ms => new Date(ms).toISOString());
  const answer = await callTool(client, 'list_calendar_events', { calendarId: calendarUrl, startDate, endDate, limit: 100 });
  const page = answer.failed ? [] : /"title"/.test(answer.message) ? [jsonOf(answer.message)].flat() : [];
  const complete = !answer.failed && page.length < 100;
  if (!complete) check(`list_calendar_events gave every row from ${startDate} to ${endDate}`, false, answer.failed ? publishable(answer.message) : 'a full page');
  return complete ? page.filter(({ title }) => title === `${RAW6} ${name}` || String(title).startsWith(`${RAW6} ${name} `)) : undefined;
}

async function measureEarlyEnd(raw, calendarUrl, clients) {
  const DATE = '2027-02-10';
  const records = [];
  for (const clock of ['000030', '100000']) {
    const name = `end-${clock}`;
    const record = await raw.store(name, [], untimedSeries(name, [['edited', DATE, `DTSTART:${DATE.replaceAll('-', '')}T${clock}`]]));
    if (record) records.push({ name, record, day: DATE, title: `${RAW6} ${name} edited`, what: `edited, stored at T${clock}` });
  }
  if (records[0]) records.push({ ...records[0], day: '2027-02-17', title: `${RAW6} ${records[0].name}`, what: 'the series\' own, a date' });
  for (const { what, name, record, day, title } of records) {
    console.log(`\n${what}, on ${day}; each window starts a day before that day does`);
    for (const zone of ['UTC', ...RAW6_ZONES]) {
      const dayMs = instantOf(`${day}T00:00:00`, zone);
      for (const [end, ms] of [['15 seconds', 15 * SECOND], ['45 seconds', 45 * SECOND], ['11 hours', 11 * HOUR], ['3 days (the control)', 3 * DAY]]) {
        const window = { startMs: dayMs - DAY, endMs: dayMs + ms };
        const { blocks } = await raw.expand(record, window);
        const cells = [`REPORT ${yesNo(blocks.some(block => prop(block, 'SUMMARY') === `SUMMARY:${title}`))}`];
        for (const { client, zone: configured } of clients) {
          const rows = await rowsBetween(client, calendarUrl, name, window);
          cells.push(`built server in ${configured} ${rows === undefined ? 'not measured' : yesNo(rows.some(row => row.title === title))}`);
        }
        measured(`listed, ${what}, window ends ${end} into the day in ${zone}, ${utcStamp(window.endMs)}`, cells.join('; '));
      }
    }
  }
}

async function measureSameDay(raw, calendarUrl, { client, zone }) {
  const plain = date => wholeDay('DTSTART', date);
  for (const [name, what, edits] of [
    ['alone', 'one edited occurrence, stored at T000030 on its own date', [['X', '2027-02-10', 'DTSTART:20270210T000030']]],
    ['x-first', 'that one (X), and the next one moved to the same day as a date (Y); X stored first',
      [['X', '2027-02-10', 'DTSTART:20270210T000030'], ['Y', '2027-02-17', plain('2027-02-10')]]],
    ['y-first', 'the same, Y stored first', [['Y', '2027-02-17', plain('2027-02-10')], ['X', '2027-02-10', 'DTSTART:20270210T000030']]],
    ['off-000030', 'both moved to 2027-02-12, no date of the series: X at T000030, Y a date',
      [['X', '2027-02-10', 'DTSTART:20270212T000030'], ['Y', '2027-02-17', plain('2027-02-12')]]],
    ['off-000000', 'the same, X at T000000', [['X', '2027-02-10', 'DTSTART:20270212T000000'], ['Y', '2027-02-17', plain('2027-02-12')]]],
    ['off-date', 'the same, X a date (the control)', [['X', '2027-02-10', plain('2027-02-12')], ['Y', '2027-02-17', plain('2027-02-12')]]],
  ]) {
    console.log(`\n${what}`);
    const record = await raw.store(name, [], untimedSeries(name, edits));
    if (!record) continue;
    measured('stored', `\n${titledLines(recordBlocks((await raw.read(record)).text))}`);
    const window = daysFrom('2027-01-31', '2027-03-03');
    const { answer, blocks } = await raw.expand(record, window);
    measured('the server\'s expansion', `${answer}\n${titledLines(inOrder(blocks))}`);
    const rows = await rowsBetween(client, calendarUrl, name, window);
    measured(`list_calendar_events in ${zone}`, rows === undefined ? 'not measured' : `${rows.length} row(s)`);
    for (const row of rows ?? []) console.log(`  ${readFields(row)}`);
  }
}

/** A weekly Sydney series at 02:30 whose third date, 2027-10-03, skips that time. */
const skippedSeries = title => [onDay('DTSTART', '2027-09-19', '02:30'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;COUNT=5', `SUMMARY:${title}`];

async function measureNamedAfterSkipped(raw) {
  // The edited occurrence starts at 15:00: at the series' own start, the one-per-start rule would hide whether it replaced that one.
  for (const [name, what, date, clock] of [
    ['named-0230', 'named T023000 on the skipped day', '2027-10-03', '02:30'],
    ['named-0330', 'named T033000 on the skipped day', '2027-10-03', '03:30'],
    ['named-other', 'named T043000 on the skipped day, a start the series never has (the control for two)', '2027-10-03', '04:30'],
    ['named-ordinary', 'named T023000 a week later (the control for one)', '2027-10-10', '02:30'],
  ]) {
    console.log(`\n${what}, moved to 15:00 that day`);
    const title = `${RAW6} ${name}`;
    const record = await raw.store(name, RAW_ZONE_DEFINITION, [skippedSeries(title),
      [onDay('DTSTART', date, '15:00'), 'DURATION:PT1H', onDay('RECURRENCE-ID', date, clock), `SUMMARY:${title} edited`]]);
    if (!record) continue;
    measured('stored', `\n${titledLines(recordBlocks((await raw.read(record)).text))}`);
    const { answer, blocks } = await raw.expand(record, daysFrom('2027-09-15', '2027-10-25'));
    measured('the server\'s expansion', `${answer}\n${titledLines(inOrder(blocks))}`);
    const that = blocks.filter(block => clockIn(wallMs(keyOf(prop(block, 'DTSTART'))), RAW_ZONE).startsWith(date));
    measured(`occurrences listed on ${date}`, that.length);
  }
}

/** Hold a fresh copy of that series while a person edits it in the web app, printing the record at each change. */
async function watchAppEdits(raw) {
  const title = `${RAW6} watched ${RUN}`;
  const record = await raw.store('watched', RAW_ZONE_DEFINITION, [skippedSeries(title)]);
  if (!record) return;
  const show = text => titledLines(recordBlocks(text));
  let { text: last } = await raw.read(record);
  const started = prop(seriesBlock(recordBlocks(last)), 'DTSTART');
  measured('stored', `\n${show(last)}`);
  console.log(`In the web app, in ${JSON.stringify(CAL_NAME)}, open "${title}" on Sunday 3 October 2027 and change the title of that`);
  console.log('occurrence only; then move all occurrences an hour later. This ends once the series has moved, or after 25 minutes.');
  for (const until = Date.now() + 25 * 60 * SECOND; Date.now() < until;) {
    await new Promise(resolve => setTimeout(resolve, 5 * SECOND));
    const { text: now } = await raw.read(record);
    if (now === last) continue;
    last = now;
    measured(`changed at ${new Date().toISOString()}, now stored`, `\n${show(now)}`);
    if (prop(seriesBlock(recordBlocks(now)), 'DTSTART') !== started) return;
  }
  measured('the series was moved in the web app', 'no, not before the wait ended');
}

async function runRaw6(calendarUrl) {
  if (process.argv[4] === 'watch') {
    await withRawRecords(calendarUrl, raw => section('3b. The skipped occurrence edited in the web app, then the series moved', () => watchAppEdits(raw)));
    return;
  }
  const clients = [];
  try {
    for (const zone of RAW6_ZONES) {
      const client = createClient({ env: { ...process.env, FASTMAIL_TIMEZONE: zone } });
      clients.push({ client, zone });
      await client.init();
      const configured = await configuredZoneOf(client);
      check(`a server started in ${zone} is configured for it`, configured === zone, configured);
      if (configured !== zone) return;
    }
    await withRawRecords(calendarUrl, async (raw) => {
      await section('1. An untimed occurrence of an all-day series, in windows that end early in its day', () => measureEarlyEnd(raw, calendarUrl, clients));
      await section('2. An untimed occurrence stored just after midnight, and another on the same day', () => measureSameDay(raw, calendarUrl, clients[1]));
      await section('3a. An edited occurrence named at a skipped time, and at the hour after it', () => measureNamedAfterSkipped(raw));
    });
  } finally {
    for (const { client } of clients) client.close();
  }
}

// --- raw7: stored times that do not exist

const RAW7 = 'MCP-146 raw7';
// From before the month a month 00 of 2027 would count back to, to after the one a month 13 would roll over to.
const RAW7_WINDOW = ['2026-12-01', '2028-03-01'];
/** A Sydney clock spelled as given, which need not exist. */
const clockLine = (name, value) => `${name};TZID=${RAW_ZONE}:${value}`;

/** The condition a refusal's body names and the server's reason, both its own words about a record this phase wrote. */
const refusalIn = (body) => {
  const error = el(body, 'error') ?? '';
  const [, condition = body ? 'a body that names no condition' : 'no body'] = /<(?:[\w-]+:)?([a-z][\w-]*)/.exec(error) ?? [];
  const reason = el(body, 'responsedescription');
  return `${condition}${reason ? `, "${publishable(unescapeXml(reason))}"` : ''}`;
};

/** This server's rows of one record, by address or title, read page by page over the window. */
async function rowsOf({ client, calendarUrl }, url, title) {
  const [startDate, endDate] = RAW7_WINDOW;
  const rows = [];
  for (let position = 0; ; position += 100) {
    const answer = await callTool(client, 'list_calendar_events', { calendarId: calendarUrl, startDate, endDate, limit: 100, position });
    if (answer.failed) return { refused: publishable(answer.message) };
    const page = /"title"/.test(answer.message) ? [jsonOf(answer.message)].flat() : [];
    rows.push(...page.filter(row => row.title === title || row.title === `${title} edited` || (row.url && pathOf(row.url) === pathOf(url))));
    if (page.length < 100) return { rows };
  }
}

const eventLines = blocks => blocks.map(block => `\n  ${[timesOf(block), ...['RRULE', 'SUMMARY'].flatMap(name => linesNamed(block.lines, name)).map(line => shownLine(line))].join('  ')}`).join('');

/** Store one record, print what became of it, and remove it, so that no later case is read beside it.
 *  `shown` keeps the occurrences of a long series worth printing; `occurrence` is also asked for alone. */
async function measureImpossible(context, raw, { name, definition = RAW_ZONE_DEFINITION, blocks, occurrence, shown = () => true }) {
  const title = `${RAW7} ${name}`;
  const uid = `mcp-146-raw-${name}-${RUN}`.toLowerCase();
  const { url } = raw.adopt(new URL(`${uid}.ics`, context.calendarUrl).href);
  const sent = recordText(uid, definition, blocks.map((lines, i) => [...lines, `SUMMARY:${title}${i ? ' edited' : ''}`]));
  try {
    const put = await writeRaw('PUT', url, sent, { 'If-None-Match': '*' });
    measured('the PUT', succeeded(put) ? accepted(put) : `${accepted(put)}, naming ${refusalIn(put.text)}`);
    const got = await dav('GET', url);
    if (!succeeded(got)) {
      measured('a GET', outcomeOf(got));
      return;
    }
    measured('a GET holds', `${compareText(sent, got.text)}${eventLines(recordBlocks(got.text))}`);
    const [was, is] = [sent, got.text].map(text => unfold(text).split('\n').filter(Boolean));
    for (const line of is.filter(line => !was.includes(line))) console.log(`  added or changed: ${shownLine(line)}`);
    for (const line of was.filter(line => !is.includes(line))) console.log(`  not returned: ${shownLine(line)}`);

    const listed = await expansionOf(context.calendarUrl, url, daysFrom(...RAW7_WINDOW)).catch(err => ({ answer: `the REPORT failed: ${publishable(err.message)}`, blocks: [] }));
    measured('the server\'s expansion', `${listed.answer}${eventLines(listed.blocks.filter(block => shown(block.lines.join('\n'))))}`);

    const { rows, refused } = await rowsOf(context, url, title);
    measured('list_calendar_events', refused === undefined ? `${rows.length} row(s)` : `refused: ${refused}`);
    for (const row of (rows ?? []).filter(row => shown(JSON.stringify(row)))) console.log(`  ${readFields(row)}`);
    for (const args of [{}, ...(occurrence ? [{ occurrence }] : [])]) {
      const answer = await callTool(context.client, 'get_calendar_event', { eventId: url, ...args });
      const notes = answer.failed ? '' : answer.message.split('\n').filter(line => line.startsWith('Note:')).map(line => `; ${publishable(line)}`).join('');
      measured(`get_calendar_event${args.occurrence ? `, occurrence ${args.occurrence}` : ''}`, answer.failed ? `refused: ${publishable(answer.message)}` : readFields(jsonOf(answer.message)) + notes);
    }
  } finally {
    // What this leaves, the end of the phase removes and reports.
    await writeRaw('DELETE', url).catch(() => undefined);
  }
}

const START = clockLine('DTSTART', '20270107T090000');
const single = (name, ...lines) => ({ name, blocks: [lines] });
const editedAt = (name, start, rule = 'RRULE:FREQ=WEEKLY;COUNT=6') => ({
  name, occurrence: '2027-01-27T22:00:00Z',
  blocks: [[START, 'DURATION:PT1H', rule], [clockLine('DTSTART', start), 'DURATION:PT1H', clockLine('RECURRENCE-ID', '20270128T090000')]],
});
/** The same in a series at 9:00 from another date, its third occurrence the edited one. */
const editedNear = (name, first, start, length = 'DURATION:PT1H') => {
  const [begins, named] = [0, 14].map(days => `${addDays(first, days).replaceAll('-', '')}T090000`);
  return {
    name, occurrence: isoOf(keyOf(clockLine('RECURRENCE-ID', named))),
    blocks: [[clockLine('DTSTART', begins), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;COUNT=6'], [clockLine('DTSTART', start), length, clockLine('RECURRENCE-ID', named)]],
  };
};
/** A weekly series at 9:00 in `zone`, the occurrence of `named` starting on `day`, at 25:00 and in the same zone unless `startZone` says otherwise. */
const editedIn = (name, zone, definition, { first = '2027-01-07', named = '2027-01-28', day = named, startZone = zone, clock = '250000' } = {}) => {
  const line = (property, date, time, tzid = zone) => `${property};TZID=${tzid}:${date.replaceAll('-', '')}T${time}`;
  const id = line('RECURRENCE-ID', named, '090000');
  return {
    name, definition, occurrence: isoOf(keyOf(id)),
    blocks: [[line('DTSTART', first, '090000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;COUNT=6'], [line('DTSTART', day, clock, startZone), 'DURATION:PT1H', id]],
  };
};
const editedDay = (name, ...start) => ({
  name, definition: [], occurrence: '2027-01-28',
  blocks: [['DTSTART;VALUE=DATE:20270107', 'DURATION:P1D', 'RRULE:FREQ=WEEKLY;COUNT=6'], [...start, 'DURATION:P1D', 'RECURRENCE-ID;VALUE=DATE:20270128']],
});
/** One event in a zone whose only definition part gives two offsets. */
const twoOffsets = (name, zone, ...offsets) => ({
  name, definition: definitionOf(zone, ['DTSTART:19700101T000000', 'TZOFFSETFROM:+1000', ...offsets.map(offset => `TZOFFSETTO:${offset}`)]),
  blocks: [[`DTSTART;TZID=${zone}:20270107T090000`, 'DURATION:PT1H']],
});
const UNTIMED = 'SHOW-WITHOUT-TIME;VALUE=BOOLEAN:TRUE';
const IMPOSSIBLE = [
  ['control: a time that exists', single('E0', START, clockLine('DTEND', '20270107T100000'))],
  ['an end in month 13', single('E1', START, clockLine('DTEND', '20271307T100000'))],
  ['an end at 25:00', single('E2', START, clockLine('DTEND', '20270107T250000'))],
  ['an end at 24:00', single('E3', START, clockLine('DTEND', '20270107T240000'))],
  ['an end at minute 60', single('E4', START, clockLine('DTEND', '20270107T096000'))],
  ['an end on 30 February', single('E5', clockLine('DTSTART', '20270228T090000'), clockLine('DTEND', '20270230T100000'))],
  ['an all-day end on 30 February', { ...single('E6', 'DTSTART;VALUE=DATE:20270228', 'DTEND;VALUE=DATE:20270230'), definition: [] }],
  ['an end that is a word', single('E7', START, 'DTEND:SOON')],
  ['a length that is a word', single('E8', START, 'DURATION:SOON')],
  ['a blank length', single('E9', START, 'DURATION:')],
  ['two lengths', single('E10', START, 'DURATION:PT2H', 'DURATION:PT5H')],
  ['a start and an end in month 13', single('E11', clockLine('DTSTART', '20271307T090000'), clockLine('DTEND', '20271307T100000'))],
  ['the occurrence of 28 January on 30 February', editedAt('S1', '20270230T090000')],
  ['the occurrence of 28 January at 25:00', editedAt('S2', '20270128T250000')],
  ['the occurrence of 28 January at minute 60', editedAt('S3', '20270128T096000')],
  ['the occurrence of 28 January in month 13', editedAt('S4', '20271307T090000')],
  ['as S1, in a series of every weekday, which has its own occurrence on 2 March', {
    ...editedAt('S5', '20270230T090000', 'RRULE:FREQ=WEEKLY;BYDAY=MO,TU,WE,TH,FR;COUNT=42'),
    shown: said => / edited|202701(27T22|28)|2027-01-(27T22|28)|20270(301T22|302|230)|2027-0(3-01T22|3-02|2-30)/.test(said),
  }],
  ['a series from 16 September, the occurrence of 30 September at 26:30 on 2 October, which rolls over to a time the zone skips', editedNear('S6', '2027-09-16', '20271002T263000')],
  ['a series from 18 March, the occurrence of 1 April at 26:30 on 3 April, which rolls over to a time that comes twice', editedNear('S7', '2027-03-18', '20270403T263000')],
  ['the occurrence of 28 January in month 00', editedAt('S8', '20270014T090000')],
  ['the occurrence of 28 January on day 00', editedAt('S9', '20270200T090000')],
  ['the occurrence of 28 January at second 60', editedAt('S10', '20270114T090060')],
  ['the occurrence of 28 January at 24:00', editedAt('S11', '20270114T240000')],
  ['the occurrence of 28 January at 35:00 UTC', {
    name: 'S12', occurrence: '2027-01-27T22:00:00Z',
    blocks: [[START, 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;COUNT=6'], ['DTSTART:20270113T350000Z', 'DURATION:PT1H', clockLine('RECURRENCE-ID', '20270128T090000')]],
  }],
  ['a series with no zone, the occurrence of 28 January at 25:00', {
    name: 'S13', definition: [], occurrence: '2027-01-28T09:00:00',
    blocks: [['DTSTART:20270107T090000', 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;COUNT=6'], ['DTSTART:20270128T250000', 'DURATION:PT1H', 'RECURRENCE-ID:20270128T090000']],
  }],
  // Sydney's clocks give 2:00 to 3:00 twice on 4 April 2027.
  ['as S7, stored at 2:30 on 4 April itself', editedNear('S14', '2027-03-18', '20270404T023000')],
  ['as S14, at 2:45 for 30 minutes, ending at 2:15 in the second pass', editedNear('S15', '2027-03-18', '20270404T024500', 'DURATION:PT30M')],
  ['as S14, with an end of 3:30 in place of the length', editedNear('S16', '2027-03-18', '20270404T023000', clockLine('DTEND', '20270404T033000'))],
  ['as S14, at 1:30 for 90 minutes, ending at 2:00 in the second pass', editedNear('S17', '2027-03-18', '20270404T013000', 'DURATION:PT90M')],
  ['the occurrence of 28 January at 25:00 in a zone named UTC', {
    name: 'S18', occurrence: '2027-01-27T22:00:00Z',
    blocks: [[START, 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;COUNT=6'], ['DTSTART;TZID=UTC:20270128T250000', 'DURATION:PT1H', clockLine('RECURRENCE-ID', '20270128T090000')]],
  }],
  ['an unedited series at 2:30, whose second occurrence is on 4 April', {
    ...single('S19', clockLine('DTSTART', '20270328T023000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;COUNT=4'), occurrence: '2027-04-03T15:30:00Z',
  }],
  ['the same, with an end of 3:30 in place of the length', {
    ...single('S20', clockLine('DTSTART', '20270328T023000'), clockLine('DTEND', '20270328T033000'), 'RRULE:FREQ=WEEKLY;COUNT=4'), occurrence: '2027-04-03T15:30:00Z',
  }],
  ['a series in New York, the occurrence of 28 January at 25:00', editedIn('S21', NEW_YORK, NEW_YORK_DEFINITION)],
  ['the same in Tokyo, sent with no definition', editedIn('S22', 'Asia/Tokyo', [])],
  ['the same in Etc/UTC, sent with no definition', editedIn('S23', 'Etc/UTC', [])],
  ['the same in Etc/GMT-10, sent with no definition', editedIn('S24', 'Etc/GMT-10', [])],
  ['the same in a zone named UTC, sent with a definition', editedIn('S25', 'UTC', definitionOf('UTC', ['DTSTART:19700101T000000', 'TZOFFSETFROM:+0000', 'TZOFFSETTO:+0000']))],
  ['a series in London, sent with no definition, the occurrence of 15 July at 25:00 on 14 July', editedIn('S26', 'Europe/London', [], { first: '2027-07-01', named: '2027-07-15', day: '2027-07-14' })],
  ['a series in New York, the occurrence of 28 January at 25:00 in Sydney', editedIn('S27', NEW_YORK, [...NEW_YORK_DEFINITION, ...RAW_ZONE_DEFINITION], { startZone: RAW_ZONE })],
  // Europe/London and Africa/Abidjan are at +0000 that day and are not names for UTC.
  ...['Etc/GMT', 'GMT', 'Etc/Zulu', 'Etc/Universal', 'Etc/UCT', 'Etc/GMT+0', 'Etc/Greenwich', 'Europe/London', 'Africa/Abidjan', 'Zulu', 'Universal', 'UCT']
    .map((zone, i) => [`as S22, in ${zone}`, editedIn(`S${28 + i}`, zone, [])]),
  // S27's start counts on to the time of the occurrence it stands for; this one does not.
  ['as S27, at 26:00', editedIn('S40', NEW_YORK, [...NEW_YORK_DEFINITION, ...RAW_ZONE_DEFINITION], { startZone: RAW_ZONE, clock: '260000' })],
  ['an all-day series, the occurrence of 28 January on 30 February', editedDay('A1', 'DTSTART;VALUE=DATE:20270230')],
  ['the same, untimed at midnight on day 30 of month 13', editedDay('A2', 'DTSTART:20271330T000000', UNTIMED)],
  ['the same, untimed at 24:00', editedDay('A3', 'DTSTART:20270129T240000', UNTIMED)],
  ['a series that starts in month 13', single('M1', clockLine('DTSTART', '20271307T090000'), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;COUNT=4')],
  ['a rule with a space after its colon', single('R1', START, 'DURATION:PT1H', 'RRULE: UNTIL=20270128T000000Z;FREQ=WEEKLY')],
  ['the same rule without the space', single('R2', START, 'DURATION:PT1H', 'RRULE:UNTIL=20270128T000000Z;FREQ=WEEKLY')],
  ['a definition with two offsets, +1100 first', twoOffsets('Z1', RAW_ZONE, '+1100', '+0900')],
  // A zone the server knows by name could be read without its definition; an invented one cannot.
  ['the same, for an invented zone', twoOffsets('Z2', 'Probe/Invented', '+1100', '+0900')],
  ['the same, +0900 first', twoOffsets('Z3', 'Probe/Invented', '+0900', '+1100')],
  // Sydney is at +1100 that day, so Z1 cannot tell its own offset from the first line's; here all three differ.
  ['Z1 with neither offset Sydney\'s own, +0900 first', twoOffsets('Z4', RAW_ZONE, '+0900', '+0500')],
];

async function runRaw7(calendarUrl) {
  const client = createClient({ env: { ...process.env, FASTMAIL_TIMEZONE: RAW_ZONE } });
  try {
    await client.init();
    const configured = await configuredZoneOf(client);
    check(`a server started in ${RAW_ZONE} is configured for it`, configured === RAW_ZONE, configured);
    if (configured !== RAW_ZONE) return;
    await withRawRecords(calendarUrl, async (raw) => {
      for (const [what, record] of IMPOSSIBLE) await section(`${record.name}. ${what}`, () => measureImpossible({ client, calendarUrl }, raw, record));
    });
  } finally {
    client.close();
  }
}

// --- raw8: one block of a series taken off the default reminders with no flag line, beside the flag FALSE

/** A stored series' text, its one block without its flag and alarms, and with `more` lines. */
const withSeriesReminders = (stored, more) => unfold(stored)
  .replace(/^X-JMAP-USEDEFAULTALERTS[;:].*\n/gm, '').replace(/^BEGIN:VALARM\n[\s\S]*?^END:VALARM\n/gm, '')
  .replace(/^END:VEVENT$/m, () => [...more, 'END:VEVENT'].join('\n')).replaceAll('\n', '\r\n');

/** The alarms the server marked as the calendar's default, as a block stores them. */
const markedAlarms = block => block.alarms.filter(alarm => linesNamed(alarm, 'X-JMAP-DEFAULT-ALARM').length)
  .flatMap(alarm => ['BEGIN:VALARM', ...alarm, 'END:VALARM']);

/** False, having said so, when the new series does not follow the calendar's default reminders. */
async function measureUnflagged(raw, letter, change, own, keepsMarked = false) {
  const record = await raw.store(`raw8-${letter}`, RAW_ZONE_DEFINITION, [[...seriesLines(FRAMES[0], `8 ${letter}`), DEFAULTS_FLAG]], KEEP_FLAG);
  check(`${letter}: the new series was stored`, record !== undefined);
  if (!record) return undefined;
  const stored = await raw.read(record);
  const series = seriesBlock(recordBlocks(stored.text));
  check(`${letter}: the new series follows the calendar's default reminders`, followsDefaults(series),
    followsDefaults(series) ? '' : `${remindersOn(series, 47)}: the calendar needs a default reminder, so no further case is run`);
  if (!followsDefaults(series)) return false;

  const sent = change(stored.text, [...(keepsMarked ? markedAlarms(series) : []), ...own]);
  const edited = recordBlocks(sent).map(editedKey).find(Boolean);
  for (const block of recordBlocks(sent)) {
    measured(`${letter}: sent`, `${editedKey(block) ? 'the edited occurrence' : 'the series\' own'}: ${remindersOn(block, 47)}`);
  }
  const put = await writeRaw('PUT', record.url, sent, { 'If-Match': stored.etag ?? '*', ...KEEP_FLAG });
  measured(`${letter}: the PUT`, accepted(put));
  if (!succeeded(put)) return undefined;
  etagIn(put);
  await printReminders(raw, record, letter, 47, edited);
  return true;
}

async function runRaw8(calendarUrl) {
  await withRawRecords(calendarUrl, async (raw) => {
    const [occurrence, series] = [['The edited occurrence', withEditedOccurrence], ['The series\' own block', withSeriesReminders]];
    for (const [letter, [which, change], what, own, keepsMarked] of [
      ['a', occurrence, 'an alarm of its own and no flag line', popUp(47, 'raw8-a')],
      ['b', occurrence, 'no alarm and no flag line', []],
      ['c', occurrence, 'an alarm of its own and the flag FALSE, as a control', [FLAG_OFF, ...popUp(47, 'raw8-c')]],
      ['d', occurrence, 'no alarm and the flag FALSE, as a control', [FLAG_OFF]],
      ['e', series, 'an alarm of its own and no flag line', popUp(47, 'raw8-e')],
      ['f', series, 'no alarm and no flag line', []],
      ['g', series, 'no alarm and the flag FALSE, as a control', [FLAG_OFF]],
      ['h', occurrence, 'the calendar\'s default alarm as stored, one of its own and no flag line', popUp(47, 'raw8-h'), true],
      ['i', series, 'the calendar\'s default alarm as stored, one of its own and no flag line', popUp(47, 'raw8-i'), true],
    ]) if (await section(`${letter}. ${which} sent with ${what}`, () => measureUnflagged(raw, letter, change, own, keepsMarked)) === false) break;
  });
}

// --- raw9: a reminder's lines as sent, as stored, and as the expansion returns them

const ALARM_DAY = '2036-02-06';
/** Each starts with its action. None has a UID, so that one the server adds shows. No two share a
 *  trigger, which tells them apart. */
const SENT_ALARMS = new Map([
  ['email', ['ACTION:EMAIL', 'TRIGGER:-PT30M', 'SUMMARY:Probe email reminder', 'DESCRIPTION:Probe email text', `ATTENDEE:mailto:alarm@${INVITE_DOMAIN}`]],
  ['repeating pop-up', ['ACTION:DISPLAY', 'TRIGGER;RELATED=START:-PT45M', 'REPEAT:2', 'DURATION:PT5M', 'DESCRIPTION:Probe repeating']],
  ['absolute pop-up', ['ACTION:DISPLAY', 'TRIGGER;VALUE=DATE-TIME:20360130T220000Z', 'DESCRIPTION:Probe absolute']],
  ['audio', ['ACTION:AUDIO', 'TRIGGER:-PT20M', `ATTACH;VALUE=URI:https://${INVITE_DOMAIN}/sound.wav`]],
]);
const SENT_LINES = new Set([...SENT_ALARMS.values()].flat());

/** Which of `alarms` is which kind sent, and those that are none. A kind is known by any line but its
 *  action, which two share; a kind left over takes the next alarm left over with its action. */
function pairAlarms(kinds, alarms) {
  const pairs = new Map();
  const left = [...alarms];
  for (const isLike of [
    (sent, alarm) => alarm.some(line => nameOf(line) !== 'ACTION' && sent.includes(line)),
    (sent, alarm) => valueOf(linesNamed(alarm, 'ACTION')[0]) === valueOf(sent[0]),
  ]) {
    for (const kind of kinds.filter(name => !pairs.has(name))) {
      const at = left.findIndex(alarm => isLike(SENT_ALARMS.get(kind), alarm));
      if (at !== -1) pairs.set(kind, left.splice(at, 1)[0]);
    }
  }
  return { pairs, left };
}

function changeOf(from, to) {
  if (from === to) return from === undefined ? 'absent' : 'SAME';
  if (from === undefined) return 'ADDED';
  return to === undefined ? 'DROPPED' : 'DIFFERENT';
}

/** A line of a reminder fit to print: one the server wrote can name the account or hold an id. */
function shownAlarmLine(line) {
  if (line === undefined) return '(none)';
  if (SENT_LINES.has(line)) return line;
  if (nameOf(line) === 'ATTENDEE') return shownPerson(line);
  return [...SENT_LINES].some(sent => nameOf(sent) === nameOf(line)) ? redact(line) : shownLine(line);
}

const sameLines = (from, to) => {
  if (!from || !to) return 'no, one of them has no such reminder';
  if (from.join('\n') === to.join('\n')) return 'yes';
  return from.toSorted().join('\n') === to.toSorted().join('\n') ? 'yes, in another order' : 'no';
};

/** One reminder in three columns, then in one line. */
function printAlarm(label, sent, stored, listed) {
  const columns = [sent, stored, listed].map(alarm => alarm ?? []);
  console.log(`  ${label}: as sent  |  as stored  |  as the expansion returns it`);
  for (const name of new Set(columns.flat().map(nameOf))) {
    const [was, is, shown] = columns.map(lines => lines.filter(line => nameOf(line) === name));
    for (let i = 0; i < Math.max(was.length, is.length, shown.length); i++) {
      console.log(`    ${[was[i], is[i], shown[i]].map(shownAlarmLine).join('  |  ')}` +
        `  ->  stored ${changeOf(was[i], is[i])}, expansion ${changeOf(is[i], shown[i])}`);
    }
  }
  measured(`${label}: stored equals sent`, sameLines(sent, stored));
  measured(`${label}: expansion equals stored`, sameLines(stored, listed));
}

/** A weekly series of four whose second occurrence is edited, with the reminders named on both blocks. */
function storeAlarms(raw, name, kinds) {
  const alarms = kinds.flatMap(kind => ['BEGIN:VALARM', ...SENT_ALARMS.get(kind), 'END:VALARM']);
  const second = addDays(ALARM_DAY, 7);
  return raw.store(name, RAW_ZONE_DEFINITION, [
    [onDay('DTSTART', ALARM_DAY), 'DURATION:PT1H', 'RRULE:FREQ=WEEKLY;COUNT=4', `SUMMARY:MCP-146 raw9 ${RUN}`, ...alarms],
    [onDay('RECURRENCE-ID', second), onDay('DTSTART', second), 'DURATION:PT1H', `SUMMARY:MCP-146 raw9 edited ${RUN}`, ...alarms],
  ]);
}

async function printAlarms(raw, record, kinds) {
  const stored = recordBlocks((await raw.read(record)).text);
  const { answer, blocks } = await raw.expand(record, { startMs: dateMs(ALARM_DAY) - 3 * DAY, endMs: dateMs(ALARM_DAY) + 45 * DAY });
  measured('the expansion', answer);
  const listed = byKey(blocks);
  const [first, second] = [ALARM_DAY, addDays(ALARM_DAY, 7)].map(date => keyOf(onDay('DTSTART', date)));
  for (const [where, storedBlock, listedBlock] of [
    ['series block, listed as its first occurrence', seriesBlock(stored), listed.get(first)],
    ['edited occurrence', stored.find(block => editedKey(block) === second), listed.get(second)],
  ]) {
    check(`${where}: found in the store and in the expansion`, storedBlock !== undefined && listedBlock !== undefined,
      `stored ${yesNo(storedBlock)}, listed ${yesNo(listedBlock)}`);
    const [inStore, inList] = [storedBlock, listedBlock].map(block => block?.alarms ?? []);
    measured(`${where}: reminders sent, stored, listed`, `${kinds.length}, ${inStore.length}, ${inList.length}`);
    const [ofStore, ofList] = [inStore, inList].map(alarms => pairAlarms(kinds, alarms));
    for (const kind of kinds) printAlarm(`${where}, ${kind}`, SENT_ALARMS.get(kind), ofStore.pairs.get(kind), ofList.pairs.get(kind));
    for (const [from, { left }] of [['stored', ofStore], ['listed', ofList]]) {
      for (const alarm of left) console.log(`  ${where}, ${from} and like none sent: ${alarm.map(shownAlarmLine).join('  |  ')}`);
    }
  }
}

async function runRaw9(calendarUrl) {
  const kinds = [...SENT_ALARMS.keys()];
  await withRawRecords(calendarUrl, async (raw) => {
    const isStored = await section('Four reminders on a series and on its edited occurrence', async () => {
      const record = await storeAlarms(raw, 'raw9-all', kinds);
      check('the series with all four was stored', record !== undefined);
      if (record) await printAlarms(raw, record, kinds);
      return record !== undefined;
    });
    if (isStored !== false) return;
    for (const [i, kind] of kinds.entries()) {
      await section(`The PUT of all four was refused. Alone: ${kind}`, async () => {
        const record = await storeAlarms(raw, `raw9-${i + 1}`, [kind]);
        if (!record) return;
        measured(`${kind}, alone: the PUT`, accepted(record.put));
        await printAlarms(raw, record, [kind]);
      });
    }
  });
}

// --- split: one occurrence and every later one, changed or deleted through this server's tools

/** The class of the tool's answer, by its leading words after what a thrown error is wrapped in. A
 *  refused argument only ends with "Nothing was changed." or "Nothing was deleted." */
function splitOutcome({ failed, message, noAnswer }) {
  if (noAnswer) return 'no answer';
  const said = message.replace(/^(MCP error -?\d+: )?(Tool execution failed: )?/, '');
  return /^(Not confirmed|Not as asked|Not removed|Not declined|Nothing was (changed|written|deleted))/.exec(said)?.[0] ?? (failed ? 'refused'
    : /^(Calendar event (updated|created|deleted)\.|Deleted the occurrence of|One occurrence deleted from|One occurrence of a repeating invitation declined|Repeating event deleted)/.test(said) ? 'done' : 'unrecognised');
}

/** One block's reminders: those the probe invented by action, trigger and whether the id line is the
 *  one it sent (`idLine`), any other only counted. */
function splitReminders(block, idLine) {
  const flag = flagOf(block);
  if (flag === 'TRUE') return `on the calendar's defaults, ${block.alarms.length} alarm(s)`;
  const invented = block.alarms.filter(alarm => valueOf(linesNamed(alarm, 'TRIGGER')[0]) === '-PT37M');
  const said = invented.map((alarm) => {
    const id = linesNamed(alarm, 'UID')[0];
    return `${linesNamed(alarm, 'ACTION')[0] ?? 'no ACTION'} TRIGGER -PT37M, ${id === undefined ? 'no id line' : id === idLine ? 'the id line sent' : 'an id line that was not sent'}`;
  });
  const others = block.alarms.length - invented.length;
  return `flag ${flag}; ${[...said, ...(others ? [`${others} alarm(s) the probe did not send`] : [])].join('; ') || 'no alarm'}`;
}

const linkKinds = block => linesNamed(block.lines, 'RELATED-TO')
  .map(line => /;RELTYPE="?(FIRST|NEXT|PARENT|CHILD|SIBLING)"?[;:]/i.exec(line)?.[1] ?? 'of another kind or none').join('+') || 'none';

/** What a GET holds of each record, and what the expansion lists across them. `records` maps a name to one. */
async function printSplit(raw, records, { window, idLine }) {
  const listed = [];
  for (const [name, record] of Object.entries(records)) {
    const blocks = recordBlocks((await raw.read(record)).text);
    const perBlock = (label, say) => measured(`${name}, ${label} per block`, blocks.map(say).join(' | '));
    measured(`${name}: event blocks`, blocks.length);
    for (const block of blocks) {
      console.log(`  ${timesOf(block)}  ${['RRULE', 'EXDATE', 'SUMMARY'].flatMap(line => linesNamed(block.lines, line)).map(line => shownLine(line)).join('  ')}`);
    }
    measured(`${name}: rule`, linesNamed(seriesBlock(blocks)?.lines ?? [], 'RRULE').map(line => shownLine(line)).join(' and ') || 'none');
    perBlock('related-to link', linkKinds);
    perBlock('SEQUENCE', numberIn);
    perBlock('reminders', block => splitReminders(block, idLine));
    const { answer, blocks: shown } = await raw.expand(record, daysFrom(...window));
    if (!shown.length) measured(`${name}: listed by the server's expansion`, `nothing, ${answer}`);
    listed.push(...shown.map(block => ({ name, block })));
  }
  const starts = listed.map(({ block }) => keyOf(prop(block, 'DTSTART')) ?? '');
  measured(`occurrences listed across the records, ${window.join(' to ')}`, `${listed.length}, at ${new Set(starts).size} different starts`);
  listed.map(({ name, block }, i) => ({ start: starts[i], line: `  ${name}: ${timesOf(block)}  ${shownLine(prop(block, 'SUMMARY') ?? 'SUMMARY:(none)')}` }))
    .sort((a, b) => a.start.localeCompare(b.start)).forEach(({ line }) => console.log(line));
}

async function callFrom(client, tool, record, from, args = {}) {
  if (!isMinted(new URL('.', record.url).href)) throw new Error('refusing a write outside a collection this probe minted');
  const answer = await callTool(client, tool, { eventId: record.url, fromOccurrence: isoOf(keyOf(from)), ...args });
  const outcome = splitOutcome(answer);
  measured('the tool\'s answer', outcome);
  if (outcome === 'no answer') return { ...answer, outcome };
  measured('it arrived as an internal error (code -32603)', yesNo(answer.code === -32603 || /^MCP error -32603: /.test(answer.message)));
  if (outcome !== 'done') measured('it says a record is stored as something else than was sent', yesNo(answer.message.includes('what the calendar server now holds is')));
  return { ...answer, outcome };
}

/** The new series an update made: by the id in its answer, else as a record of this run's that is
 *  none of `known`. */
async function newSeriesOf({ calendarUrl }, answer, known) {
  const isKnown = url => known.some(record => pathOf(record.url) === pathOf(url) || record.uid === url);
  const id = [...answer.message.matchAll(/event id:? "([^"]+)"/gi)].map(([, found]) => found).find(found => !isKnown(found));
  if (id !== undefined) {
    const url = new URL(`${encodeURIComponent(id)}.ics`, calendarUrl).href;
    if (isMinted(new URL('.', url).href) && succeeded(await dav('GET', url))) {
      measured('the new series is found by', 'the id in the answer');
      return { url, uid: id };
    }
  }
  const url = (await rawRecordsLeft(calendarUrl)).find(found => !isKnown(found));
  measured('the new series is found by', `${url ? 'listing the calendar' : 'nothing: no new record is in the calendar'}, the answer giving ${id === undefined ? 'no id' : 'an id with no record'}`);
  return url && { url };
}

function sayPrevious({ data }) {
  let previous;
  try {
    previous = JSON.parse(data ?? '{}').previousICalendar;
  } catch { /* Said below as a field that is not there. */ }
  measured('the answer has a previousICalendar', typeof previous === 'string' ? `yes, with ${recordBlocks(previous).length} event block(s)` : 'no');
}

/** Run a phase's cases, and check that the phase leaves nothing. `runCases` is given the store and a
 *  function that runs one case on a record made for it, if any, then removes everything this run left. */
async function withCases(calendarUrl, runCases) {
  const there = new Set((await fetchResources(calendarUrl)).map(({ href }) => pathOf(href)));
  await withRawRecords(calendarUrl, raw => runCases(raw, (what, name, definition, blocks, run, headers) => section(what, async () => {
    try {
      const record = blocks && await raw.store(name, definition, blocks, headers);
      if (record || !blocks) await run(record);
    } finally {
      // The end of the phase tries again, and reports what is still there.
      for (const url of await rawRecordsLeft(calendarUrl).catch(() => [])) await writeRaw('DELETE', url).catch(() => undefined);
    }
  })));
  const added = (await fetchResources(calendarUrl)).filter(({ href }) => !there.has(pathOf(href))).length;
  check('the calendar holds no record that was not there before this phase', added === 0, `${added} found${added ? ', left for `cleanup`' : ''}`);
}

const SPLIT_ID_LINE = `UID:mcp-146-split-alarm-${RUN}`;
const splitAlarm = (...idLine) => ['BEGIN:VALARM', ...idLine, 'TRIGGER;RELATED=START:-PT37M', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM'];
const splitTitle = (name, word) => `MCP-146 split ${name}${word ? ` ${word}` : ''} ${RUN}`;
const SPLIT_WINDOW = ['2027-01-31', '2027-03-28'];

async function runSplit(client, calendarUrl) {
  const context = { client, calendarUrl };
  const weekly = (date, ...rule) => [onDay('DTSTART', date), 'DURATION:PT1H', ['RRULE:FREQ=WEEKLY', ...rule].join(';')];
  const editedOn = (name, date, ...more) => [onDay('DTSTART', date), 'DURATION:PT1H', onDay('RECURRENCE-ID', date), `SUMMARY:${splitTitle(name, 'edited')}`, ...more];

  await withCases(calendarUrl, async (raw, runCase) => {
    const splitCase = (what, name, blocks, run, headers) => runCase(what, `split-${name}`, RAW_ZONE_DEFINITION, blocks, run, headers);
    /** An update from `from`, and what it leaves; `known` holds the records there before it. */
    const updateFrom = async (record, from, args, known = [record], options = {}) => {
      const answer = await callFrom(client, 'update_calendar_event', record, from, args);
      if (options.says && !answer.noAnswer) measured(`it says "${options.says}"`, yesNo(answer.message.includes(options.says)));
      const made = await newSeriesOf(context, answer, known);
      if (made) raw.adopt(made.url);
      await printSplit(raw, { original: record, ...(made ? { 'new series': made } : {}) }, { window: SPLIT_WINDOW, ...options });
      return made;
    };

    const s1 = [[...weekly('2027-02-03'), `SUMMARY:${splitTitle('S1')}`]];
    await splitCase('S1. A weekly series with no end, a title change from the 3rd occurrence', 's1', s1, async (record) => {
      const made = await updateFrom(record, onDay('DTSTART', '2027-02-17'), { title: splitTitle('S1', 'later') });
      console.log('\nS7. The same call again, from the original\'s 2nd occurrence, now its last');
      await updateFrom(record, onDay('DTSTART', '2027-02-10'), { title: splitTitle('S1', 'later') }, [record, ...(made ? [made] : [])],
        { says: 'that is its last occurrence' });
    });
    await splitCase('S7. A series already split from its 5th occurrence, split again from its 2nd', 's7', [[...weekly('2027-02-03'), `SUMMARY:${splitTitle('S7')}`]], async (record) => {
      const made = await updateFrom(record, onDay('DTSTART', '2027-03-03'), { title: splitTitle('S7', 'later') });
      console.log('\nThe second split');
      await updateFrom(record, onDay('DTSTART', '2027-02-10'), { title: splitTitle('S7', 'between') }, [record, ...(made ? [made] : [])]);
    });

    await splitCase('S2. A daily series of 8 with an exclusion and an edited occurrence each side, a time change from the 4th', 's2', [
      [onDay('DTSTART', '2027-02-08'), 'DURATION:PT1H', 'RRULE:FREQ=DAILY;COUNT=8', onDay('EXDATE', '2027-02-09'), onDay('EXDATE', '2027-02-13'), `SUMMARY:${splitTitle('S2')}`],
      editedOn('S2', '2027-02-10'), editedOn('S2', '2027-02-14'),
    ], record => updateFrom(record, onDay('DTSTART', '2027-02-11'),
      Object.fromEntries([['start', '13:00'], ['end', '14:00']].map(([side, clock]) => [side, isoOf(keyOf(onDay('DTSTART', '2027-02-11', clock)))]))));

    await splitCase('S3. A series on the calendar\'s defaults, an edited occurrence after the cut with its own reminder, a title change from the 2nd', 's3', [
      [...weekly('2027-02-03', 'COUNT=6'), `SUMMARY:${splitTitle('S3')}`, DEFAULTS_FLAG], editedOn('S3', '2027-02-17', FLAG_OFF, ...splitAlarm()),
    ], async (record) => {
      measured('before the call, reminders per block', recordBlocks((await raw.read(record)).text).map(block => splitReminders(block)).join(' | '));
      await updateFrom(record, onDay('DTSTART', '2027-02-10'), { title: splitTitle('S3', 'later') });
    }, KEEP_FLAG);

    await splitCase('S4. An edited occurrence after the cut whose reminder has an id line, a title change from the 2nd', 's4', [
      [...weekly('2027-02-03', 'COUNT=6'), `SUMMARY:${splitTitle('S4')}`], editedOn('S4', '2027-02-17', ...splitAlarm(SPLIT_ID_LINE)),
    ], async (record) => {
      const options = { idLine: SPLIT_ID_LINE };
      measured('before the call, reminders per block', recordBlocks((await raw.read(record)).text).map(block => splitReminders(block, options.idLine)).join(' | '));
      await updateFrom(record, onDay('DTSTART', '2027-02-10'), { title: splitTitle('S4', 'later') }, [record], options);
    });

    await splitCase('S5. An all-day series ending on a date, made timed from the 3rd', 's5', [
      [wholeDay('DTSTART', '2027-02-03'), 'DURATION:P1D', 'RRULE:FREQ=WEEKLY;UNTIL=20270303', `SUMMARY:${splitTitle('S5')}`],
    ], record => updateFrom(record, wholeDay('DTSTART', '2027-02-17'), { start: '2027-02-17T09:00:00', end: '2027-02-17T10:00:00', timeZone: RAW_ZONE }));

    await splitCase('S6. delete_calendar_event from the 3rd of a series with an edited occurrence after the cut', 's6', [
      [...weekly('2027-02-03', 'COUNT=6'), `SUMMARY:${splitTitle('S6')}`], editedOn('S6', '2027-02-24'),
    ], async (record) => {
      const answer = await callFrom(client, 'delete_calendar_event', record, onDay('DTSTART', '2027-02-17'));
      if (!answer.noAnswer) sayPrevious(answer);
      await printSplit(raw, { original: record }, { window: SPLIT_WINDOW });
    });
  });
}

// --- delete1: one occurrence deleted through this server's tool

const deleteTitle = (name, word) => `MCP-146 delete1 ${name}${word ? ` ${word}` : ''} ${RUN}`;
const DELETE_WINDOW = ['2027-01-31', '2027-03-28'];
const FORM_WORDS = { TZID: 'a clock in a zone', 'VALUE=DATE': 'a date', UTC: 'UTC', floating: 'a clock with no zone' };
/** The value the tools take for the occurrence a line names: one with no zone is given as its own clock. */
const occurrenceNamed = line => (formOf(line) === 'floating' ? isoOf(valueOf(line)).replace(/Z$/, '') : isoOf(keyOf(line)));
const titleLine = block => shownLine(prop(block, 'SUMMARY') ?? 'SUMMARY:(none)');

/** Print what a GET holds of a record and what the expansion lists, and return both. */
async function printDeleteState(raw, record, when, windows) {
  const blocks = recordBlocks((await raw.read(record)).text);
  const inSeries = name => linesNamed(seriesBlock(blocks)?.lines ?? [], name);
  measured(`${when}, event blocks`, blocks.length);
  for (const block of blocks) console.log(`  ${timesOf(block)}  ${titleLine(block)}`);
  const rule = inSeries('RRULE').map(line => shownLine(line)).join(' and ') || 'none';
  measured(`${when}, rule`, rule);
  measured(`${when}, exclusions`, inSeries('EXDATE').map(line => `${shownLine(line)} (${FORM_WORDS[formOf(line)]})`).join(', ') || 'none');
  measured(`${when}, SEQUENCE per block`, blocks.map(numberIn).join(' | '));
  const listed = [];
  for (const window of windows) {
    const { answer, blocks: found } = await raw.expand(record, daysFrom(...window));
    measured(`${when}, occurrences listed, ${window.join(' to ')}`, found.length || `none, ${answer}`);
    for (const block of inOrder(found)) console.log(`  ${timesOf(block)}  ${titleLine(block)}`);
    listed.push(...found);
  }
  return { blocks, rule, listed: inOrder(listed) };
}

async function runDelete1(client, calendarUrl) {
  /** What a line names, without the `Z` an expansion can add to a clock stored with no zone. */
  const nameless = line => (keyOf(line) ?? 'none').replace(/Z$/, '');
  const startsOf = ({ listed }) => listed.map(block => nameless(prop(block, 'DTSTART')));
  const words = starts => starts.join(', ') || 'none';

  await withCases(calendarUrl, async (raw, runCase) => {
    /** One case. `target` is the occurrence's original start; `leaves`, the start the listing should
     *  lose: null where another occurrence stands there too, at `shared`. */
    const deleteCase = (what, name, { definition = RAW_ZONE_DEFINITION, blocks, target, leaves = target, shared, windows = [DELETE_WINDOW] }) =>
      runCase(`${name}. ${what}`, `delete1-${name}`, definition, blocks, async (record) => {
        const before = await printDeleteState(raw, record, 'before', windows);
        if (!isMinted(new URL('.', record.url).href)) throw new Error('refusing a write outside a collection this probe minted');
        const answer = await callTool(client, 'delete_calendar_event', { eventId: record.url, occurrence: occurrenceNamed(target) });
        const outcome = splitOutcome(answer);
        measured('the tool\'s answer', ['done', 'no answer'].includes(outcome) ? outcome : `${outcome}: ${firstSentence(answer.message)}`);
        if (!answer.noAnswer) sayPrevious(answer);
        const after = await printDeleteState(raw, record, 'after', windows);

        const [was, is] = [startsOf(before), startsOf(after)];
        const [lost, gained] = [was.filter(start => !is.includes(start)), is.filter(start => !was.includes(start))];
        measured('starts no longer listed', words(lost));
        if (gained.length) measured('starts newly listed', words(gained));
        if (shared) {
          const at = ({ listed }) => listed.filter(block => nameless(prop(block, 'DTSTART')) === nameless(shared)).map(titleLine).join(' and ') || 'nothing';
          measured('listed at the shared start', `before, ${at(before)}; after, ${at(after)}`);
        }
        if (outcome === 'done') {
          const exclusions = linesNamed(seriesBlock(after.blocks)?.lines ?? [], 'EXDATE').filter(line => keyOf(line) === keyOf(target));
          check(`${name}: one exclusion at the original start, in the series' own form`, exclusions.length === 1 && formOf(exclusions[0]) === formOf(target));
          check(`${name}: no block is left for the occurrence`, !after.blocks.some(block => editedKey(block) === keyOf(target)));
          check(`${name}: the rule and its count are kept`, after.rule === before.rule);
          check(`${name}: the listing loses ${leaves === null ? 'no start' : 'that start alone'}`,
            was.length > 0 && gained.length === 0 && words(lost) === (leaves === null ? 'none' : nameless(leaves)));
        } else if (['refused', 'Nothing was deleted'].includes(outcome)) {
          check(`${name}: the listing is as it was, as the answer says`, was.length > 0 && words(was) === words(is));
        }
      });

    const on = date => onDay('DTSTART', date);
    const rule = (...parts) => ['RRULE:FREQ=WEEKLY', ...parts].join(';');
    const series = (name, ...parts) => [on('2027-02-03'), 'DURATION:PT1H', rule(...parts), `SUMMARY:${deleteTitle(name)}`];
    const edited = (name, date, start) => [start, 'DURATION:PT1H', onDay('RECURRENCE-ID', date), `SUMMARY:${deleteTitle(name, 'edited')}`];

    const moved = onDay('DTSTART', '2027-02-17', '11:00');
    await deleteCase('An occurrence edited on its own: moved two hours, with its own title', 'D1',
      { blocks: [series('D1', 'COUNT=6'), edited('D1', '2027-02-17', moved)], target: on('2027-02-17'), leaves: moved });
    await deleteCase('The first occurrence of a counted series', 'D2', { blocks: [series('D2', 'COUNT=6')], target: on('2027-02-03') });
    for (const [name, frame, length, start, target] of [
      ['D3', 'a floating', 'PT1H', 'DTSTART:20270203T090000', 'DTSTART:20270217T090000'],
      ['D4', 'an all-day', 'P1D', wholeDay('DTSTART', '2027-02-03'), wholeDay('DTSTART', '2027-02-17')],
      ['D5', 'a UTC', 'PT1H', 'DTSTART:20270203T090000Z', 'DTSTART:20270217T090000Z'],
    ]) {
      await deleteCase(`A middle occurrence of ${frame} series`, name,
        { definition: [], blocks: [[start, `DURATION:${length}`, rule('COUNT=6'), `SUMMARY:${deleteTitle(name)}`]], target });
    }
    // The 3rd occurrence, edited, stands at the start of the unedited 4th.
    const shared = on('2027-02-24');
    for (const [name, which, target] of [['D6a', 'the hidden one, unedited', shared], ['D6b', 'the covering one, edited', on('2027-02-17')]]) {
      await deleteCase(`Of two occurrences at one start, ${which}`, name,
        { blocks: [series(name, 'COUNT=6'), edited(name, '2027-02-17', shared)], target, leaves: null, shared });
    }
    await deleteCase('The last occurrence, edited', 'D7',
      { blocks: [series('D7', 'COUNT=4'), edited('D7', '2027-02-24', on('2027-02-24'))], target: on('2027-02-24') });
    // Just under the 8 years the tool looks, and before 2038, where a clock of 32 bits ends. Listed in
    // two short windows: one across them would expand the calendar's other endless series for 8 years.
    await deleteCase('The only other occurrence is 417 weeks away', 'D8',
      { blocks: [series('D8', 'INTERVAL=417', 'COUNT=2')], target: on('2027-02-03'), windows: [DELETE_WINDOW, ['2035-01-28', '2035-02-04']] });
  });
}

// --- guests: this server's own writes to a series with guests, sent with scheduling on. SENDS MAIL.

const GUESTS = ['a', 'b'].map(who => `guest-${who}@${RUN.toLowerCase()}.${INVITE_DOMAIN}`);
const ADDRESSES = /[^\s;:,="'<>]+@[^\s;:,="'<>]+/g;
const isUnreachable = address => /^[^@\s]+@([a-z0-9-]+\.)+invalid$/i.test(address);
/** Who `guests2` invites: the guest stored bare, then the one stored with the web app's parameters. */
const GUESTS2 = [GIVEN_GUESTS[0] ?? GUESTS[0], GIVEN_GUESTS[1] ?? GUESTS[1]];
if (IS_SWAPPED) GUESTS2.reverse();
/** Who the second event of `guests2` names, asking the server to send nothing. Always invented. */
const UNMAILED_GUEST = `guest-c@${RUN.toLowerCase()}.${INVITE_DOMAIN}`;
const mayBeInvited = address => isUnreachable(address) || GIVEN_GUESTS.includes(address.toLowerCase());
/** Lower-case; set before the phase's first write, and until then no organiser passes the guard. */
let ownAddresses = new Set();

/** Ends the phase, before the request it was raised for. */
class MailGuardError extends Error {}

/** Refuse a record that could mail anyone real. For `received` everyone but this account is at
 *  `.invalid`, its organiser included; otherwise its organiser is this account and everyone else in
 *  it is at `.invalid` or, for `guests2`, given by the operator. A line it cannot read is refused too. */
function guardPeople(data) {
  // A parser can take one for a line break, so the rest of a folded address would go unread here.
  if (/\r(?!\n)/.test(data)) throw new MailGuardError('a record holds a carriage return on its own');
  const lines = unfold(data).split(/[\r\n]+/).filter(line => /^([\w-]+\.)?(ORGANIZER|ATTENDEE)/i.test(line) || /mailto:/i.test(line));
  const people = lines.map((line) => {
    const address = /^mailto:([^\s%]+@[^\s%]+)$/i.exec(wholeValue(line) ?? '')?.[1].toLowerCase();
    if (address === undefined) throw new MailGuardError('a line that names a person could not be read');
    if ((line.match(ADDRESSES) ?? []).some(found => !mayBeInvited(found) && !ownAddresses.has(found.toLowerCase()))) {
      throw new MailGuardError('a record names an address that is not this account\'s, at .invalid or one given');
    }
    return { isOrganiser: /^([\w-]+\.)?ORGANIZER/i.test(line), address };
  });
  const organisers = people.filter(({ isOrganiser }) => isOrganiser).map(({ address }) => address);
  if (MODE === 'received') {
    if (!organisers.length || !organisers.every(isUnreachable)) throw new MailGuardError('an invitation has no organiser at .invalid');
    return;
  }
  if (!organisers.every(address => ownAddresses.has(address))) throw new MailGuardError('a record is organised by someone else');
  if (!people.every(({ address }) => mayBeInvited(address) || organisers.includes(address))) throw new MailGuardError('a record has a guest that is not at .invalid or one given');
}

/** Refuse arguments that name an address: any for `received` and `retitle`, one other than the run's guests for the others. */
function guardArguments({ eventId, calendarId, ...args }) {
  const allowed = { guests: GUESTS, guests2: [...GUESTS2, UNMAILED_GUEST], answers: GUESTS, reset: GUESTS, utc: GUESTS }[MODE] ?? [];
  const named = [...(args.participants ?? []).map(({ email }) => email), ...(JSON.stringify(args).match(ADDRESSES) ?? [])];
  if (!named.every(address => allowed.includes(address) && mayBeInvited(address))) throw new MailGuardError('a tool would be given an address that is not one of the run\'s guests');
}

const TOOLS_THAT_MAIL = {
  guests: ['create_calendar_event', 'update_calendar_event', 'delete_calendar_event'],
  received: ['respond_to_calendar_event', 'update_calendar_event', 'delete_calendar_event'],
  retitle: ['update_calendar_event'],
}[MODE] ?? [];

/** The only way a phase that mails calls a tool: on its own calendar, with what the call and the
 *  stored record name checked first. Without a `record`, the call makes one. */
async function callThatMails(client, raw, tool, args, record) {
  if (!TOOLS_THAT_MAIL.includes(tool)) throw new MailGuardError('not a tool this phase calls');
  if (!isMinted(record ? new URL('.', record.url).href : args.calendarId)) throw new Error('refusing a write outside a collection this probe minted');
  const sent = record ? { ...args, eventId: record.url } : args;
  guardArguments(sent);
  if (record) guardPeople((await raw.read(record)).text);
  return callTool(client, tool, sent);
}

/** What the result of an answer to an invitation means for mail: it has no words about it, so this is
 *  from the description of `respond_to_calendar_event`. */
const RESPOND_MAIL = {
  answered: ['nothing in this result; the tool\'s description says the server emails the organizer a reply for each address answered', 'answered'],
  unchanged: ['nothing in this result; the tool\'s description says an answer already given sends nothing', 'nothing sent'],
};
/** Print what an answer says of mail, never that any went, and its sentences about it. `result` is
 *  the field an answer to an invitation came with. Returns the first in a few words. */
function sayMail({ message, result }) {
  const said = scrubbed(message).split(/(?<=\.)\s+/).filter(sentence => /\b(e?mail|scheduling|invit|cancell|organi[sz]er)/i.test(sentence)).join(' ');
  const found = [
    [/scheduling was left on/i, 'scheduling was left on, so the calendar server decides', 'scheduling on'],
    [/may be mailed/i, 'someone may be mailed', 'someone may be mailed'],
    [/may (already )?have (already )?(been )?mailed/i, 'someone may already have been mailed', 'someone may have been mailed'],
    [/scheduling was suppressed|mail(s|ed)? no ?one/i, 'scheduling was suppressed, so nobody was to be mailed', 'scheduling off'],
  ].filter(([words]) => words.test(said)).map(([, ...says]) => says);
  if (!found.length) found.push(RESPOND_MAIL[result] ?? ['nothing in words this probe knows', 'nothing known said of mail']);
  measured('what it says of mail', found.map(([verdict]) => verdict).join('; '));
  console.log(`  its words: ${said || 'none about mail'}`);
  return found[0][1];
}

async function printGuestState(calendarUrl, raw, when) {
  const urls = await rawRecordsLeft(calendarUrl);
  measured(`${when}, records of this case`, urls.length);
  for (const [i, url] of urls.entries()) {
    const blocks = recordBlocks((await raw.read({ url })).text);
    const perBlock = say => blocks.map(say).join(' | ');
    const label = `${when}, record ${i + 1}`;
    measured(`${label}, event blocks`, blocks.length);
    for (const block of blocks) console.log(`  ${timesOf(block)}  ${titleLine(block)}`);
    measured(`${label}, rule`, linesNamed(seriesBlock(blocks)?.lines ?? [], 'RRULE').map(line => shownLine(line)).join(' and ') || 'none');
    measured(`${label}, SEQUENCE per block`, perBlock(numberIn));
    measured(`${label}, attendees per block`, perBlock(({ lines }) => {
      const attendees = linesNamed(lines, 'ATTENDEE');
      return `${attendees.length}, ${attendees.filter(line => isUnreachable((wholeValue(line) ?? '').replace(/^mailto:/i, ''))).length} of them guests`;
    }));
  }
}

/** The address to organise as, once `ownAddresses` is set; undefined, having said so, when there is none. */
async function organiserLogin(calendarUrl) {
  const own = await calendarAddresses(calendarUrl);
  const login = own.find(address => address.toLowerCase() === USERNAME.toLowerCase());
  // The tools make the login the organiser, and refuse guests where the calendar does not list it.
  check('the account\'s login is one of the calendar\'s own addresses', login !== undefined);
  if (login !== undefined) ownAddresses = new Set(own.map(address => address.toLowerCase()));
  return login;
}

async function runGuests(client, calendarUrl) {
  const login = await organiserLogin(calendarUrl);
  if (login === undefined) return;

  // Six weeks out: the server can send nothing for an event that has ended.
  const first = addDays(msDate(Date.now()), 42);
  const week = n => addDays(first, 7 * (n - 1));
  const at = (date, clock = '09:00') => isoOf(keyOf(onDay('DTSTART', date, clock)));
  const moved = date => ({ start: at(date, '11:00'), end: at(date, '12:00') });
  const guests = count => GUESTS.slice(0, count).map(email => ({ email }));
  const titled = (name, word) => `MCP-146 guests ${name}${word ? ` ${word}` : ''} ${RUN}`;
  const rule = { frequency: 'weekly', count: 4 };
  const [update, remove] = ['update_calendar_event', 'delete_calendar_event'];

  /** Name, what is called, how many guests the stored event has, the tool, and its arguments. */
  const cases = [
    ['G18', 'the control: a whole-series title change with notify: false, which must mail nobody', 2, update, { series: true, title: titled('G18', 'changed'), notify: false }],
    ['G01', 'create a weekly series with two guests', 0, 'create_calendar_event',
      { calendarId: calendarUrl, title: titled('G01'), start: `${first}T09:00:00`, end: `${first}T10:00:00`, timeZone: RAW_ZONE, recurrenceRule: rule, participants: guests(2), reminders: [] }],
    ['G02', 'whole series, the title', 2, update, { series: true, title: titled('G02', 'changed') }],
    ['G03', 'whole series, the time', 2, update, { series: true, ...moved(first) }],
    ['G04', 'whole series, the rule', 2, update, { series: true, recurrenceRule: rule }],
    ['G05', 'repeat turned off', 2, update, { series: true, clearFields: ['recurrenceRule'] }],
    ['G06', 'repeat turned on, on a single event', 2, update, { recurrenceRule: rule }],
    ['G07', 'one occurrence, the title', 2, update, { occurrence: at(week(3)), title: titled('G07', 'changed') }],
    ['G08', 'one occurrence, the time', 2, update, { occurrence: at(week(3)), ...moved(week(3)) }],
    ['G09', 'one occurrence deleted', 2, remove, { occurrence: at(week(3)) }],
    ['G10', 'a guest added to one occurrence', 1, update, { occurrence: at(week(3)), participants: guests(2) }],
    ['G11', 'a guest removed from one occurrence', 2, update, { occurrence: at(week(3)), participants: guests(1) }],
    ['G12', 'a guest added to the series', 1, update, { series: true, participants: guests(2) }],
    ['G13', 'a guest removed from the series', 2, update, { series: true, participants: guests(1) }],
    ['G14', 'this and all future, the title', 2, update, { fromOccurrence: at(week(3)), title: titled('G14', 'changed') }],
    ['G15', 'this and all future, deleted', 2, remove, { fromOccurrence: at(week(3)) }],
    ['G16', 'the whole series deleted', 2, remove, { series: true }],
    ['G17', 'whole series, only the reminders', 2, update, { series: true, reminders: [{ amount: 47, unit: 'minutes' }], replaceReminders: true }],
  ];
  const stored = (name, count) => count === 0 ? undefined : [[
    onDay('DTSTART', first), 'DURATION:PT1H', ...(name === 'G06' ? [] : ['RRULE:FREQ=WEEKLY;COUNT=6']), `SUMMARY:${titled(name)}`, 'SEQUENCE:0',
    `ORGANIZER:mailto:${login}`, `ATTENDEE;PARTSTAT=ACCEPTED:mailto:${login}`, ...guests(count).map(({ email }) => `ATTENDEE:mailto:${email}`),
  ]];

  let stopped = false;
  let isGated = false;
  const startedAt = Date.now();
  const called = [];
  await withCases(calendarUrl, async (raw, runCase) => {
    for (const [name, what, count, tool, args] of cases) {
      if (stopped) break;
      // Only a case that ran to its end, on a server that answered, lets the next one mail.
      stopped = true;
      await runCase(`${name}. ${what}`, `guests-${name}`, RAW_ZONE_DEFINITION, stored(name, count), async (record) => {
        if (record) await printGuestState(calendarUrl, raw, 'before');
        const answer = await callThatMails(client, raw, tool, { notify: true, ...args }, record);
        const outcome = splitOutcome(answer);
        isGated = name === 'G18' && !['done', 'no answer'].includes(outcome);
        if (isGated) {
          const isRefusal = answer.failed && /\bguests\b/i.test(scrubbed(answer.message));
          check(isRefusal ? 'the built server takes a repeating event with guests' : 'the control was done, so the calls that mail can follow', false,
            `${isRefusal ? 'it refuses one, so no further call was made' : 'no further call was made'}: ${firstSentence(answer.message)}`);
          return;
        }
        // The mail label is what the answer says: some calls are sent with scheduling off whatever `notify` is.
        const entry = { name, mail: 'nothing said of mail', outcome, titles: [titled(name), args.title] };
        called.push(entry);
        if (outcome === 'no answer') return;
        measured('the tool\'s answer', outcome === 'done' ? outcome : `${outcome}: ${firstSentence(answer.message)}`);
        entry.mail = sayMail(answer);
        await printGuestState(calendarUrl, raw, 'after');
        stopped = false;
      });
    }
  });
  if (stopped && !isGated) check('every case was run', false, `the phase stopped after ${called.length} of ${cases.length} calls`);
  if (!called.length) return;
  console.log(`\nRun stamp ${RUN}. The titles to look for in the mail; a bounce can lag. To read it, with this prefix as spelled:`);
  console.log(`  ${SCRIPT} mail ${new Date(startedAt).toISOString()} "MCP-146 guests "`);
  for (const { name, mail, outcome, titles } of called) console.log(`  ${name}  ${[...new Set(titles)].filter(Boolean).join('  then  ')}  (${mail}, ${outcome})`);
}

// --- guests2: one invitation to a guest stored bare and one stored as the web app does, and an event
// whose guest is stored with SCHEDULE-AGENT=NONE. SENDS MAIL.

const addressOf = line => (wholeValue(line) ?? '').replace(/^mailto:/i, '').toLowerCase();
/** An address fit to print: only one at `.invalid` is shown. */
function shownAddress(address) {
  if (GIVEN_GUESTS.includes(address)) return `<given guest ${GIVEN_GUESTS.indexOf(address) + 1}>`;
  if (ownAddresses.has(address)) return '<this account>';
  return isUnreachable(address) ? address : '<another address>';
}
const shownPerson = line => shownLine(line, new Map([[addressOf(line), shownAddress(addressOf(line))]]));

/** The only raw write made with scheduling on, with everyone it names checked first: a new record, or
 *  given the `etag` of the stored one, a change to it. */
async function putThatMails(url, body, etag) {
  if (!['guests2', 'answers', 'reset', 'utc'].includes(MODE)) throw new MailGuardError('not a phase that makes this write');
  if (!isMinted(new URL('.', url).href)) throw new Error('refusing a write outside a collection this probe minted');
  guardPeople(body);
  const invited = recordBlocks(body).flatMap(({ lines }) => linesNamed(lines, 'ATTENDEE')).map(addressOf)
    .filter(address => address !== USERNAME.toLowerCase());
  guardArguments({ participants: invited.map(email => ({ email })) });
  return dav('PUT', url, { body, headers: { 'Content-Type': 'text/calendar; charset=utf-8', ...(etag === undefined ? { 'If-None-Match': '*' } : { 'If-Match': etag }) } });
}

async function runGuests2(calendarUrl) {
  const login = await organiserLogin(calendarUrl);
  if (login === undefined) return;
  const title = `mcp-146 guests2 ${RUN}`;
  const [bare, asTheApp] = GUESTS2;
  const isOwn = GUESTS2.some(address => ownAddresses.has(address));
  measured('a guest given is one of this calendar\'s own addresses, which the server may not mail as it would another', yesNo(isOwn));
  const startedAt = new Date().toISOString();
  let isInvited = false;
  const inviteBoth = (raw, runCase) => runCase(title, undefined, undefined, undefined, async () => {
    const uid = `mcp-146-raw-guests2-${RUN}`.toLowerCase();
    const { url } = raw.adopt(new URL(`${uid}.ics`, calendarUrl).href);
    // Six weeks out: the server can send nothing for an event that has ended.
    const put = await putThatMails(url, recordText(uid, RAW_ZONE_DEFINITION, [[
      onDay('DTSTART', addDays(msDate(Date.now()), 42)), 'DURATION:PT1H', `SUMMARY:${title}`, 'SEQUENCE:0',
      `ORGANIZER:mailto:${login}`, `ATTENDEE;PARTSTAT=ACCEPTED:mailto:${login}`,
      `ATTENDEE:mailto:${bare}`, `ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:${asTheApp}`,
    ]]));
    check('the event was stored, scheduling on', succeeded(put), outcomeOf(put));
    if (!succeeded(put)) return;
    isInvited = true;
    measured('the people stored', `${shownAddress(bare)} was sent bare, ${shownAddress(asTheApp)} with RSVP=TRUE;PARTSTAT=NEEDS-ACTION`);
    for (const { lines } of recordBlocks((await raw.read({ url })).text)) {
      for (const line of ['ORGANIZER', 'ATTENDEE'].flatMap(name => linesNamed(lines, name))) console.log(`  ${shownPerson(line)}`);
    }
  });
  // An event of its own: an invitation names every guest, so a third on the first event would change it.
  const unmailedTitle = `mcp-146 guests2 none ${RUN}`;
  const askNoMail = (raw, runCase) => runCase(unmailedTitle, undefined, undefined, undefined, async () => {
    const uid = `mcp-146-raw-guests2-none-${RUN}`.toLowerCase();
    const { url } = raw.adopt(new URL(`${uid}.ics`, calendarUrl).href);
    const guest = `ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION;SCHEDULE-AGENT=NONE:mailto:${UNMAILED_GUEST}`;
    const put = await putThatMails(url, recordText(uid, RAW_ZONE_DEFINITION, [[
      onDay('DTSTART', addDays(msDate(Date.now()), 42)), 'DURATION:PT1H', `SUMMARY:${unmailedTitle}`, 'SEQUENCE:0',
      `ORGANIZER:mailto:${login}`, `ATTENDEE;PARTSTAT=ACCEPTED:mailto:${login}`, guest,
    ]]));
    check('the event was stored, scheduling on', succeeded(put), outcomeOf(put));
    if (!succeeded(put)) return;
    const people = recordBlocks((await raw.read({ url })).text).flatMap(({ lines }) => ['ORGANIZER', 'ATTENDEE'].flatMap(name => linesNamed(lines, name)));
    measured('the guest\'s line is stored exactly as sent', yesNo(people.includes(guest)));
    console.log(`  sent: ${shownPerson(guest)}`);
    for (const line of people) console.log(`  stored: ${shownPerson(line)}`);
  });
  await withCases(calendarUrl, async (raw, runCase) => {
    await inviteBoth(raw, runCase);
    // The first event's mail is the control: with none sent, none for the second would show nothing.
    if (isInvited) await askNoMail(raw, runCase);
    else console.log('The second event was not written, since the first was not stored.');
  });
  if (GIVEN_GUESTS.length) console.log('\nAn invitation to a given guest is in that guest\'s mailbox, and no cancellation follows it.');
  console.log('\nAn invitation to `.invalid` bounces, and a bounce can lag. To read what reached this account, with this prefix as spelled:');
  console.log(`  ${SCRIPT} mail ${startedAt} "mcp-146 guests2 "`);
  if (GIVEN_GUESTS.length) console.log('Set PROBE_GUEST_ADDRESSES for it as for this run, so that it can say which guest is which.');
}

// --- answers: a guest's stored answer after the organiser's next write of the event. SENDS MAIL.

const ANSWERED_LINES = [`ATTENDEE;RSVP=FALSE;PARTSTAT=ACCEPTED:mailto:${GUESTS[0]}`, `ATTENDEE;RSVP=TRUE;PARTSTAT=NEEDS-ACTION:mailto:${GUESTS[1]}`];
const guestLine = (block, address) => linesNamed(block.lines, 'ATTENDEE').find(line => addressOf(line) === address);
const answerOf = line => (line === undefined ? 'no line' : /;PARTSTAT=([\w-]+)/i.exec(line)?.[1].toUpperCase() ?? 'no PARTSTAT');
const STORED_FIELDS = {
  start: block => keyOf(prop(block, 'DTSTART')),
  end: block => endKeyOf(block.lines),
  title: block => wholeValue(prop(block, 'SUMMARY')),
  SEQUENCE: block => valueOf(prop(block, 'SEQUENCE')),
};
const partOf = block => (isOccurrence(block) ? 'the edited occurrence' : 'the series\' own block');

/** What became of the first guest's ACCEPTED in each block a second write sent, given the record
 *  before it and after it. An answer kept says something only when the change itself was stored. */
function answerVerdicts(before, sent, after) {
  const [was, asked, is] = [before, sent, after].map(recordBlocks);
  return asked.map((block) => {
    const label = asked.length > 1 ? `${partOf(block)}: ` : '';
    const [old, stored] = [was, is].map(blocks => blocks.find(other => editedKey(other) === editedKey(block)));
    const given = answerOf(guestLine(block, GUESTS[0]));
    if (given !== 'ACCEPTED') return `${label}not measured, since the second write sent it as ${given}`;
    if (!stored) return `${label}not measured, since the change was not stored: no such block came back`;
    const differing = other => Object.keys(STORED_FIELDS).filter(name => STORED_FIELDS[name](block) !== STORED_FIELDS[name](other));
    const raised = old ? differing(old) : ['start', 'end'];
    const changed = raised.length > 1 ? raised.filter(name => name !== 'SEQUENCE') : raised;
    const lost = differing(stored);
    const answer = answerOf(guestLine(stored, GUESTS[0]));
    const said = answer === 'ACCEPTED' ? 'answer kept' : `answer ${['NEEDS-ACTION', 'no PARTSTAT'].includes(answer) ? 'reset' : 'changed'} (${answer})`;
    if (changed.some(name => lost.includes(name))) return `${label}not measured, since the change was not stored as sent (${lost.join(', ')}); ${said}`;
    const change = changed.includes('start') ? 'the event moved' : changed.includes('end') ? 'the event got longer'
      : changed.includes('title') ? 'the title changed' : 'only SEQUENCE rose';
    return `${label}${said} ${answer === 'ACCEPTED' ? 'although' : 'when'} ${change}${lost.length ? `; not stored as sent: ${lost.join(', ')}` : ''}`;
  }).join('; ');
}

/** The times, title and SEQUENCE of each block, all of them the probe's own, and its guests' lines. */
function printAnswerBlocks(when, text, guests = GUESTS) {
  const blocks = recordBlocks(text);
  for (const block of blocks) {
    const which = blocks.length === 1 ? '' : `, ${partOf(block)}`;
    console.log(`  ${when}${which}: ${timesOf(block)}  ${titleLine(block)}  ${shownLine(prop(block, 'SEQUENCE') ?? 'SEQUENCE:(none)')}`);
    for (const [i, address] of guests.entries()) {
      const line = guestLine(block, address);
      const shown = line === undefined ? 'no line' : redact(shownLine(line, new Map([[address, `mailto:${address}`]])));
      console.log(`  ${when}${which}, guest ${'ab'[i]}: ${shown}`);
    }
  }
}

/** A stored one-block record with each of `lines` in place of its line of that name (for a person, of
 *  that address), and with `added` after the block. */
function withLinesReplaced(stored, lines, added = []) {
  const keyOfLine = line => (nameOf(line) === 'ATTENDEE' ? addressOf(line) : nameOf(line));
  const left = new Map(lines.map(line => [keyOfLine(line), line]));
  const text = unfold(stored).replace(/^BEGIN:VEVENT\n[\s\S]*?^END:VEVENT\n/m, block => block.split('\n').map((line) => {
    const put = left.get(keyOfLine(line));
    left.delete(keyOfLine(line));
    return put ?? line;
  }).join('\n') + added.map(line => `${line}\n`).join(''));
  if (left.size) throw new Error(`the stored record has no line to put ${[...left.values()].map(nameOf).join(' and ')} in place of`);
  return text.replaceAll('\n', '\r\n');
}

async function runAnswers(calendarUrl) {
  const login = await organiserLogin(calendarUrl);
  if (login === undefined) return;
  // Six weeks out: the server can send nothing for an event that has ended.
  const first = addDays(msDate(Date.now()), 42);
  const second = addDays(first, 7);
  const at = (date, from, to) => [onDay('DTSTART', date, from), onDay('DTEND', date, to)];
  const titled = (letter, word) => `mcp-146 answers ${letter} ${word} ${RUN}`;
  const own = `ATTENDEE;PARTSTAT=ACCEPTED:mailto:${login}`;
  const occurrenceOf = (block, sequence) => ['BEGIN:VEVENT', ...block.lines.filter(line => !['DTSTART', 'DTEND', 'RRULE', 'SEQUENCE'].includes(nameOf(line))),
    onDay('RECURRENCE-ID', second), ...at(second, '10:00', '11:00'), sequence, 'END:VEVENT'];

  /** Letter, title word, what the second write changes, its lines, then the first write's rule and the
   *  blocks the second adds. */
  const cases = [
    ['a', 'control', 'nothing but SEQUENCE', []],
    ['b', 'moved', 'start and end an hour later and SEQUENCE raised, guests as read back', at(first, '10:00', '11:00')],
    ['c', 'moved', 'start and end an hour later and SEQUENCE raised, guests as first written', [...at(first, '10:00', '11:00'), own, ...ANSWERED_LINES]],
    ['d', 'longer', 'only the end, an hour later, and SEQUENCE raised', [onDay('DTEND', first, '11:00')]],
    ['e', 'title', 'only the title, and SEQUENCE raised', [`SUMMARY:${titled('e', 'title changed')}`]],
    ['f', 'series', 'a weekly series moved whole, an hour later, and SEQUENCE raised', at(first, '10:00', '11:00'), ['RRULE:FREQ=WEEKLY;COUNT=4']],
    ['g', 'occurrence', 'one occurrence of a weekly series moved an hour, as a new block, and SEQUENCE raised on both', [], ['RRULE:FREQ=WEEKLY;COUNT=4'], occurrenceOf],
  ];
  const startedAt = new Date().toISOString();
  const summary = [];
  let isRefusedByGuard = false;
  await withCases(calendarUrl, async (raw, runCase) => {
    for (const [letter, word, what, lines, rule = [], addedTo] of cases) {
      if (isRefusedByGuard) break;
      let said = 'not measured, since the case ended before its first write';
      await runCase(`${letter}. ${what}`, undefined, undefined, undefined, async () => {
        const uid = `mcp-146-raw-answers-${letter}-${RUN}`.toLowerCase();
        const { url } = raw.adopt(new URL(`${uid}.ics`, calendarUrl).href);
        /** The record as a GET returns it after the write; undefined when either was refused. */
        const writeAndRead = async (which, body, etag) => {
          printAnswerBlocks(`${which}, sent`, body);
          said = `not measured, since the ${which} got no answer`;
          const put = await putThatMails(url, body, etag).catch((err) => {
            isRefusedByGuard = err instanceof MailGuardError;
            if (isRefusedByGuard) said = `not measured, since the address guard stopped the ${which}`;
            throw err;
          });
          measured(`${letter}, ${which}: the PUT`, outcomeOf(put));
          said = `not measured, since the ${which} was ${succeeded(put) ? 'accepted but not read back' : `refused (${outcomeOf(put)})`}`;
          const got = succeeded(put) ? await dav('GET', url) : undefined;
          const isRead = got !== undefined && succeeded(got);
          check(`${letter}, ${which}: the write was accepted and read back`, isRead, got && !isRead ? `GET: ${outcomeOf(got)}` : '');
          if (!isRead) return undefined;
          printAnswerBlocks(`${which}, stored`, got.text);
          return got;
        };
        const made = await writeAndRead('first write', recordText(uid, RAW_ZONE_DEFINITION, [[
          ...at(first, '09:00', '10:00'), ...rule, `SUMMARY:${titled(letter, word)}`, 'SEQUENCE:0', `ORGANIZER:mailto:${login}`, own, ...ANSWERED_LINES,
        ]]));
        if (!made) return;
        said = 'not measured, since the second write could not be built from what was stored';
        const block = recordBlocks(made.text)[0];
        const sequence = `SEQUENCE:${numberIn(block) + 1}`;
        const body = withLinesReplaced(made.text, [sequence, ...lines], addedTo?.(block, sequence));
        const changed = await writeAndRead('second write', body, made.etag ?? '*');
        if (!changed) return;
        said = 'not measured, since what came back could not be compared with what was sent';
        const verdicts = answerVerdicts(made.text, body, changed.text);
        said = letter === 'a' ? `the first write stored it as ${answerOf(guestLine(block, GUESTS[0]))}; second write: ${verdicts}` : verdicts;
      });
      summary.push(`${letter}. ${what}: ${said}`);
    }
  });
  for (const [letter, , what] of cases.slice(summary.length)) summary.push(`${letter}. ${what}: not reached`);
  console.log('\nWhat became of the ACCEPTED of guest a:');
  for (const line of summary) console.log(`  ${line}`);
  console.log('\nEvery invitation and update bounces, and a bounce can lag. To read what was mailed, with this prefix as spelled:');
  console.log(`  ${SCRIPT} mail ${startedAt} "mcp-146 answers "`);
}

// --- reset: a guest's answer the organiser's write takes back as it moves the start. SENDS MAIL.

async function resetCase(calendarUrl, raw, login, letter, word, rule) {
  // Six weeks out: the server can send nothing for an event that has ended.
  const day = addDays(msDate(Date.now()), 42);
  const at = (from, to) => [onDay('DTSTART', day, from), onDay('DTEND', day, to)];
  const uid = `mcp-146-raw-reset-${letter}-${RUN}`.toLowerCase();
  const { url } = raw.adopt(new URL(`${uid}.ics`, calendarUrl).href);
  const writeAndRead = async (which, body, etag) => {
    printAnswerBlocks(`${which}, sent`, body, GUESTS.slice(0, 1));
    const put = await putThatMails(url, body, etag);
    check(`${letter}, ${which}: the PUT was accepted`, succeeded(put), outcomeOf(put));
    if (!succeeded(put)) return undefined;
    const got = await raw.read({ url });
    printAnswerBlocks(`${which}, stored`, got.text, GUESTS.slice(0, 1));
    return got;
  };
  const made = await writeAndRead('first write', recordText(uid, RAW_ZONE_DEFINITION, [[
    ...at('09:00', '10:00'), ...rule, `SUMMARY:mcp-146 reset ${letter} ${word} ${RUN}`, 'SEQUENCE:0',
    `ORGANIZER:mailto:${login}`, `ATTENDEE;PARTSTAT=ACCEPTED:mailto:${login}`, ANSWERED_LINES[0],
  ]]));
  if (!made) return;
  const [block] = recordBlocks(made.text);
  const accepted = guestLine(block, GUESTS[0]);
  check(`${letter}: the guest is stored accepted before the change`, answerOf(accepted) === 'ACCEPTED', answerOf(accepted));
  if (answerOf(accepted) !== 'ACCEPTED') return;
  const asked = accepted.replace(/;RSVP=[^;:]*/i, '').replace(/;PARTSTAT=[^;:]*/i, ';RSVP=TRUE;PARTSTAT=NEEDS-ACTION');
  const body = withLinesReplaced(made.text, [`SEQUENCE:${numberIn(block) + 1}`, ...at('10:00', '11:00'), asked]);
  const changed = await writeAndRead('second write', body, made.etag ?? '*');
  if (!changed) return;
  const [[sent], [stored]] = [body, changed.text].map(recordBlocks);
  measured(`${letter}: the start is stored as sent`, yesNo(STORED_FIELDS.start(stored) === STORED_FIELDS.start(sent)));
  for (const [who, address] of [['the guest', GUESTS[0]], ['the organiser', login.toLowerCase()]]) {
    measured(`${letter}: the line of ${who} is stored exactly as sent`, yesNo(guestLine(stored, address) === guestLine(sent, address)));
  }
  measured(`${letter}: the guest's answer stored`, answerOf(guestLine(stored, GUESTS[0])));
  measured(`${letter}: SEQUENCE before, sent and after`, [block, sent, stored].map(STORED_FIELDS.SEQUENCE).join(', '));
}

async function runReset() {
  const name = `MCP answer reset probe ${RUN}`;
  const homeUrl = await discoverHome();
  const startedAt = new Date().toISOString();
  const removal = `${SCRIPT} cleanup ${JSON.stringify(name)}`;
  console.log(`Temporary calendar display name: ${JSON.stringify(name)}`);
  console.log(`This run deletes it at the end. Should the run be cut short, this removes it:\n  ${removal}`);
  const { calendarUrl, isMade } = await mintCollection(homeUrl, name);
  let isGone = false;
  try {
    if (!isMade) return;
    const login = await organiserLogin(calendarUrl);
    if (login === undefined) return;
    await withCases(calendarUrl, async (raw, runCase) => {
      for (const [letter, word, rule] of [['a', 'single', []], ['b', 'series', ['RRULE:FREQ=WEEKLY;COUNT=4']]]) {
        await runCase(`${letter}. ${word}: the start an hour later, the guest sent as not answered`, undefined, undefined, undefined, () => resetCase(calendarUrl, raw, login, letter, word, rule));
      }
    });
    console.log('\nEvery invitation and update bounces, and a bounce can lag. To read what was mailed, with this prefix as spelled:');
    console.log(`  ${SCRIPT} mail ${startedAt} "mcp-146 reset "`);
  } finally {
    if (isMade) {
      const del = await emptyCollection(calendarUrl) ? await writeRaw('DELETE', calendarUrl).catch(() => undefined) : undefined;
      isGone = del !== undefined && succeeded(del);
      check('DELETE of the temporary collection succeeded', isGone, del && outcomeOf(del));
    }
    if (isMade && !isGone) console.error(`The temporary calendar is still there. To remove it:\n  ${removal}`);
  }
}

// --- utc: two events stored in UTC, left for a person to edit in the web app. CAN SEND MAIL.

async function runUtc(calendarUrl) {
  const records = [
    ['single', '20120904', []],
    ['weekly', '20121107', ['RRULE:FREQ=WEEKLY;COUNT=4']],
    // `dump` prints only titles that begin "MCP-146 app".
  ].map(([word, day, rule]) => ({ word, day, rule, title: `MCP-146 app utc ${word}` }));
  const held = new Set((await fetchResources(calendarUrl)).flatMap(({ data }) => recordBlocks(data).map(titleOf)));
  const already = records.filter(({ title }) => held.has(title));
  check('neither event is in the calendar yet', already.length === 0,
    already.length ? `${already.map(({ title }) => title).join(' and ')} is there from an earlier run; nothing was written` : '');
  if (already.length) return;
  const login = await organiserLogin(calendarUrl);
  if (login === undefined) return;
  const startedAt = new Date().toISOString();
  try {
    for (const { word, day, rule, title } of records) {
      console.log(`\n${title}`);
      const uid = `mcp-146-utc-${word}-${RUN}`.toLowerCase();
      const url = new URL(`${uid}.ics`, calendarUrl).href;
      const body = recordText(uid, [], [[
        `DTSTART:${day}T090000Z`, `DTEND:${day}T100000Z`, ...rule, `SUMMARY:${title}`, 'SEQUENCE:0',
        `ORGANIZER:mailto:${login}`, `ATTENDEE;PARTSTAT=ACCEPTED:mailto:${login}`,
        ...GUESTS.map(address => `ATTENDEE;RSVP=FALSE;PARTSTAT=ACCEPTED:mailto:${address}`),
      ]]);
      printAnswerBlocks('sent', body);
      const put = await putThatMails(url, body);
      check(`${word}: the PUT was accepted`, succeeded(put), outcomeOf(put));
      if (!succeeded(put)) return;
      const got = await dav('GET', url);
      if (!succeeded(got)) throw new Error(`GET of a record just written answered ${outcomeOf(got)}`);
      printAnswerBlocks('stored', got.text);
      const [block] = recordBlocks(got.text);
      for (const name of ['DTSTART', 'DTEND']) {
        const line = prop(block, name);
        const form = line === undefined ? 'no such line' : formOf(line);
        check(`${word}: the stored ${name} ends in Z, with no TZID`, form === 'UTC', form);
      }
      for (const [i, address] of GUESTS.entries()) {
        const answer = answerOf(guestLine(block, address));
        check(`${word}: guest ${'ab'[i]} is stored accepted`, answer === 'ACCEPTED', answer);
      }
    }
  } finally {
    console.log('\nWhat was written is LEFT IN PLACE, for a person to edit in the web app. To read what was mailed, with');
    console.log('this prefix as spelled; a bounce can lag:');
    console.log(`  ${SCRIPT} mail ${startedAt} "MCP-146 app utc "`);
    console.log('To remove the calendar, with everything in it, scheduling off:');
    printCleanupCommand();
  }
}

// --- seed328 to seed328f, seed343 and seed343b: records left for a person to change in the web app, most by a switch to floating time, which cannot make most of them.

const UNLISTED_ZONE = 'Probe/Unlisted';
const fixedZone = (tzid, offset) => definitionOf(tzid, ['DTSTART:19700101T000000', `TZOFFSETFROM:${offset}`, `TZOFFSETTO:${offset}`]);
const inZone = zone => (name, clock) => `${name};TZID=${zone}:${clock}`;
const [inSydney, inTokyo, inUnlisted] = [RAW_ZONE, 'Asia/Tokyo', UNLISTED_ZONE].map(inZone);
const inUtc = (name, clock) => `${name}:${clock}Z`;
const onDate = (name, day) => `${name};VALUE=DATE:${day}`;
/** One hour from `hour` on `day`. */
const seedHour = (line, day, hour) => [line('DTSTART', `${day}T${hour}0000`), line('DTEND', `${day}T${String(+hour + 1).padStart(2, '0')}0000`)];
const seedEdited = (line, day, hour, times) => [line('RECURRENCE-ID', `${day}T${hour}0000`), ...times];

// `dump` prints only titles that begin "MCP-146 app".
const toSeed = ([word, definition, blocks]) => ({ word, definition, blocks, title: `MCP-146 app f328 ${word}` });

const SEEDS_328 = [
  // Sydney is at +10:00 until 7 October 2012, then at +11:00.
  ['utcocc', RAW_ZONE_DEFINITION, [
    [...seedHour(inSydney, '20121001', '13'), 'RRULE:FREQ=DAILY;COUNT=10'],
    seedEdited(inSydney, '20121002', '13', seedHour(inUtc, '20121002', '03')), // the series' own moment
    seedEdited(inSydney, '20121003', '13', seedHour(inUtc, '20121003', '13')), // the series' clock digits
    seedEdited(inSydney, '20121004', '13', seedHour(inUtc, '20121004', '05')), // another time
  ]],
  ['ownzone', fixedZone(UNLISTED_ZONE, '+0500'), [
    [...seedHour(inUnlisted, '20121015', '13'), 'RRULE:FREQ=DAILY;COUNT=10'],
    seedEdited(inUnlisted, '20121017', '13', seedHour(inUnlisted, '20121017', '15')),
  ]],
  // update_calendar_event refuses another time for this series only because one occurrence has its own start.
  ['offmenu', RAW_ZONE_DEFINITION, [
    [...seedHour(inSydney, '20121101', '13'), 'RRULE:FREQ=MONTHLY;BYMONTHDAY=1,3;COUNT=4'],
    seedEdited(inSydney, '20121103', '13', seedHour(inSydney, '20121103', '15')),
  ]],
  // And for this one because its rule sets hours.
  ['nostep', RAW_ZONE_DEFINITION, [[...seedHour(inSydney, '20121205', '13'), 'RRULE:FREQ=DAILY;BYHOUR=13,16;COUNT=10']]],
  ['alldayocc', RAW_ZONE_DEFINITION, [
    [...seedHour(inSydney, '20121210', '13'), 'RRULE:FREQ=DAILY;COUNT=10'],
    seedEdited(inSydney, '20121212', '13', [onDate('DTSTART', '20121212'), onDate('DTEND', '20121213')]),
  ]],
  ['allday', [], [[onDate('DTSTART', '20121020'), onDate('DTEND', '20121021'), 'RRULE:FREQ=DAILY;COUNT=8']]],
  ['single', RAW_ZONE_DEFINITION, [seedHour(inSydney, '20121028', '13')]],
  ['tail', [...RAW_ZONE_DEFINITION, ...fixedZone('Asia/Tokyo', '+0900')], [
    // The end is the last second of 16 November in Sydney.
    [...seedHour(inSydney, '20121105', '13'), 'RRULE:FREQ=DAILY;UNTIL=20121116T125959Z'],
    seedEdited(inSydney, '20121112', '13', seedHour(inSydney, '20121112', '15')),
    seedEdited(inSydney, '20121114', '13', seedHour(inTokyo, '20121114', '13')), // the series' clock digits
  ]],
  ['utcseries', [], [
    [...seedHour(inUtc, '20121120', '02'), 'RRULE:FREQ=DAILY;COUNT=8'],
    seedEdited(inUtc, '20121122', '02', seedHour(inUtc, '20121122', '04')),
  ]],
].map(toSeed);

const SEEDS_328B = [
  ['floatname', RAW_ZONE_DEFINITION, [
    [...seedHour(inSydney, '20130204', '13'), 'RRULE:FREQ=DAILY;COUNT=10'],
    ['RECURRENCE-ID:20130206T130000', ...seedHour(inSydney, '20130206', '15')],
  ]],
  ['alldayzoned', RAW_ZONE_DEFINITION, [
    [onDate('DTSTART', '20130304'), onDate('DTEND', '20130305'), 'RRULE:FREQ=DAILY;COUNT=8'],
    [onDate('RECURRENCE-ID', '20130306'), ...seedHour(inSydney, '20130306', '10')],
  ]],
].map(toSeed);

const SEEDS_328C = [
  ['unread', [...RAW_ZONE_DEFINITION, ...fixedZone(UNLISTED_ZONE, '+0500')], [
    [...seedHour(inSydney, '20130401', '13'), 'RRULE:FREQ=DAILY;COUNT=10'],
    // This server cannot place a start in a zone the runtime does not know.
    seedEdited(inSydney, '20130403', '13', seedHour(inUnlisted, '20130403', '13')),
  ]],
  // Sydney is at +10:00.
  ['utcmove', RAW_ZONE_DEFINITION, [
    [...seedHour(inSydney, '20130506', '13'), 'RRULE:FREQ=DAILY;COUNT=10'],
    seedEdited(inSydney, '20130507', '13', seedHour(inUtc, '20130507', '13')), // the series' clock digits
    seedEdited(inSydney, '20130508', '13', seedHour(inUtc, '20130508', '03')), // the series' own moment
    seedEdited(inUtc, '20130509', '03', seedHour(inUtc, '20130509', '03')), // that moment, spelled as its name is
  ]],
  ['datemove', [...RAW_ZONE_DEFINITION, ...fixedZone('Asia/Tokyo', '+0900')], [
    [...seedHour(inSydney, '20130603', '13'), 'RRULE:FREQ=DAILY;COUNT=10'],
    seedEdited(inSydney, '20130605', '13', seedHour(inTokyo, '20130605', '13')),
  ]],
  // Sydney skips 02:00 to 03:00 on 6 October 2013, so both clocks name one moment.
  ['skipped', RAW_ZONE_DEFINITION, [
    [inSydney('DTSTART', '20131004T023000'), inSydney('DTEND', '20131004T030000'), 'RRULE:FREQ=DAILY;COUNT=6'],
    [inSydney('RECURRENCE-ID', '20131006T023000'), inSydney('DTSTART', '20131006T033000'), inSydney('DTEND', '20131006T040000')],
  ]],
].map(toSeed);

/** Half an hour a day at 02:30 from `first`, the occurrence of `skipped` edited, its start and its name both at 03:30: Sydney skips 02:00 to 03:00 that day. */
const laterBoth = (word, first, skipped) => [word, RAW_ZONE_DEFINITION, [
  [inSydney('DTSTART', `${first}T023000`), inSydney('DTEND', `${first}T030000`), 'RRULE:FREQ=DAILY;COUNT=6'],
  [inSydney('RECURRENCE-ID', `${skipped}T033000`), inSydney('DTSTART', `${skipped}T033000`), inSydney('DTEND', `${skipped}T040000`)],
]];
const SEEDS_328D = [laterBoth('laterboth', '20141003', '20141005'), laterBoth('laterboth2', '20151002', '20151004')].map(toSeed);

const SEEDS_328E = [
  // Sydney skips 02:00 to 03:00 on 2 October 2016.
  ['latertokyo', [...RAW_ZONE_DEFINITION, ...fixedZone('Asia/Tokyo', '+0900')], [
    [inSydney('DTSTART', '20160930T023000'), inSydney('DTEND', '20160930T030000'), 'RRULE:FREQ=DAILY;COUNT=6'],
    [inSydney('RECURRENCE-ID', '20161002T033000'), inTokyo('DTSTART', '20161002T033000'), inTokyo('DTEND', '20161002T043000')],
  ]],
].map(toSeed);

const SEEDS_328F = [
  // The rule gives 13:00 on 1 March. Once the series is on floating time, which the calendar server places as
  // UTC, the edited occurrence starts at that occurrence's moment.
  ['offmenukept', RAW_ZONE_DEFINITION, [
    [...seedHour(inSydney, '20170201', '13'), 'RRULE:FREQ=MONTHLY;BYMONTHDAY=1,3;COUNT=6'],
    seedEdited(inSydney, '20170203', '13', seedHour(inUtc, '20170301', '13')),
  ]],
].map(toSeed);

/** An hour a day at 13:00 from `first`, the occurrence of `edited` at 15:00 under a name with no zone; `people` are on both blocks. */
const floatName = (word, first, edited, people = []) => ({
  word, definition: RAW_ZONE_DEFINITION, title: `MCP-146 app f343 ${word.replace('-', ' ')}`,
  blocks: [
    [...seedHour(inSydney, first, '13'), 'RRULE:FREQ=DAILY;COUNT=10', ...people],
    [`RECURRENCE-ID:${edited}T130000`, ...seedHour(inSydney, edited, '15'), ...people],
  ],
});
const SEEDS_343 = [floatName('floatname', '20130304', '20130306'), floatName('floatname-b', '20130401', '20130403')];

async function runSeeds343b(calendarUrl) {
  const login = await organiserLogin(calendarUrl);
  if (login === undefined) return;
  const people = [`ORGANIZER:mailto:${login}`, `ATTENDEE;PARTSTAT=ACCEPTED:mailto:${login}`, `ATTENDEE;RSVP=FALSE;PARTSTAT=ACCEPTED:mailto:${GUESTS[0]}`];
  // Sydney is at +10:00 on every date here.
  await runSeeds(calendarUrl, [
    floatName('floatname-c', '20130506', '20130508'),
    floatName('floatname-d', '20130603', '20130605'),
    floatName('floatname-e', '20130701', '20130703'),
    floatName('floatname-f', '20130805', '20130807'),
    floatName('floatname-g', '20130902', '20130904', people),
  ]);
}

/** `printBeside`, pairing blocks by the RECURRENCE-ID as written: `editedKey` throws on a zone with no known offset. */
function printSeed(sent, got) {
  printLines('VCALENDAR', calendarLines(sent), calendarLines(got));
  const [sentBlocks, gotBlocks] = [sent, got].map(recordBlocks);
  const idOf = block => valueOf(prop(block, 'RECURRENCE-ID'));
  for (const id of new Set([...sentBlocks, ...gotBlocks].map(idOf))) {
    const [was, is] = [sentBlocks, gotBlocks].map(blocks => blocks.find(block => idOf(block) === id));
    const where = id === undefined ? 'VEVENT' : 'VEVENT, an edited occurrence';
    printLines(where, was?.lines ?? [], is?.lines ?? []);
    for (const alarm of is?.alarms ?? []) printLines(`${where}: VALARM`, [], alarm);
  }
}

/** Store one record and print it beside what a GET returns; its url and that text, or undefined when it was refused. */
async function writeSeed(calendarUrl, { word, title, definition, blocks }) {
  const uid = `mcp-146-${MODE}-${word}-${RUN}`.toLowerCase();
  const url = new URL(`${uid}.ics`, calendarUrl).href;
  const body = recordText(uid, definition, blocks.map(lines => [...lines, `SUMMARY:${title}`, 'SEQUENCE:0']));
  const put = await writeRaw('PUT', url, body, { 'If-None-Match': '*' });
  check(`${word}: the PUT was accepted`, succeeded(put), outcomeOf(put));
  if (!succeeded(put)) {
    for (const block of recordBlocks(body)) printLines('VEVENT', block.lines, []);
    return;
  }
  const { text: stored } = await readRecord({ url });
  printSeed(body, stored);
  for (const [when, data] of [['sent', body], ['stored', stored]]) {
    const lines = definitionsOf(data).flat();
    console.log(`  time zone definitions ${when}:${lines.length ? '' : ' none'}`);
    for (const line of lines) console.log(`    ${publishable(line)}`);
  }
  return { url, stored };
}

/** Whether the calendar holds none of these titles yet. */
async function areNew(calendarUrl, seeds) {
  const held = new Set((await fetchResources(calendarUrl)).flatMap(({ data }) => recordBlocks(data).map(titleOf)));
  const already = seeds.filter(({ title }) => held.has(title));
  check(`none of the ${seeds.length} records is in the calendar yet`, already.length === 0,
    already.length ? `from an earlier run: ${already.map(({ title }) => title).join(', ')}; nothing was written` : '');
  return already.length === 0;
}

async function runSeeds(calendarUrl, seeds) {
  if (!await areNew(calendarUrl, seeds)) return;
  try {
    for (const seed of seeds) await section(seed.title, () => writeSeed(calendarUrl, seed));
  } finally {
    console.log('\nWhat was written is LEFT IN PLACE, for a person to change in the web app.');
    console.log('To remove the calendar, with everything in it, scheduling off:');
    printCleanupCommand();
  }
}

// --- float328: the switch to floating time through update_calendar_event, no time passed. Each expected value is
// what the web app stored: docs/fastmail-action-availability.md, "Taking the time zone off an event".

const noZone = (name, clock) => `${name}:${clock}`;
const weeklyOfFour = [...seedHour(inSydney, '20160606', '13'), 'RRULE:FREQ=WEEKLY;COUNT=4'];
// Sydney is at +10:00 on every date here.
const SEEDS_FLOAT328 = [
  ['single', RAW_ZONE_DEFINITION, [seedHour(inSydney, '20160601', '13')]],
  ['series', [...RAW_ZONE_DEFINITION, ...fixedZone('Asia/Tokyo', '+0900')], [
    weeklyOfFour,
    seedEdited(inSydney, '20160613', '13', seedHour(inSydney, '20160613', '15')),
    seedEdited(inSydney, '20160620', '13', seedHour(inTokyo, '20160620', '13')), // the series' clock digits
  ]],
  ['one', RAW_ZONE_DEFINITION, [weeklyOfFour]],
  ['later', RAW_ZONE_DEFINITION, [weeklyOfFour]],
].map(([word, definition, blocks]) => ({ word, definition, blocks, title: `MCP-146 app f328 live ${word}` }));

const linesOf = (block, ...names) => names.flatMap(name => linesNamed(block?.lines ?? [], name));
/** Check that the block holds that one line of the property. */
function checkLine(label, block, name, expected) {
  const lines = linesOf(block, name);
  check(label, lines.length === 1 && lines[0] === expected, lines.map(line => shownLine(line)).join(' and ') || `no ${name}`);
}
/** Check that nothing of the block changed but its number and stamps. */
function checkUntouched(label, before, after) {
  const [was, is] = [before, after].map(block => (block?.lines ?? []).filter(line => !['SEQUENCE', ...STAMPS].includes(nameOf(line))));
  const changed = namesDiffering(was, is);
  check(label, after !== undefined && changed === 'none', changed === 'none' ? '' : changed);
}
const editedOn = (blocks, day) => blocks.find(block => isOccurrence(block) && valueOf(prop(block, 'RECURRENCE-ID')).startsWith(day));

/** Make the call, then read the record again: its blocks before and after. */
async function floatIt(client, { url, stored }, args) {
  const answer = await updateEvent(client, url, { ...args, timeZone: 'floating' });
  const outcome = splitOutcome(answer);
  check('update_calendar_event made the change', outcome === 'done', outcome);
  if (outcome !== 'done') console.log(`  its answer: ${shownError(answer.message, { url })}`);
  const { text: now } = await readRecord({ url });
  console.log('  The record before the call, and after it:');
  printSeed(stored, now);
  return { before: recordBlocks(stored), after: recordBlocks(now) };
}

const FLOAT_STEPS = {
  async single({ client }, record) {
    const { after: [event] } = await floatIt(client, record, {});
    checkLine('the start is at 13:00 with no zone', event, 'DTSTART', noZone('DTSTART', '20160601T130000'));
    checkLine('the end is at 14:00 with no zone', event, 'DTEND', noZone('DTEND', '20160601T140000'));
  },

  async series({ client }, record) {
    const { before, after } = await floatIt(client, record, { series: true });
    checkLine('the series starts at 13:00 with no zone', after.find(block => !isOccurrence(block)), 'DTSTART', noZone('DTSTART', '20160606T130000'));
    const names = after.filter(isOccurrence).flatMap(block => linesOf(block, 'RECURRENCE-ID')).sort();
    const expected = ['20160613T130000', '20160620T130000'].map(clock => noZone('RECURRENCE-ID', clock));
    check('both RECURRENCE-IDs are at 13:00 with no zone', names.join() === expected.join(), names.map(line => shownLine(line)).join(' and ') || 'none');
    checkLine('the occurrence at 15:00 in Sydney is at 15:00 with no zone', editedOn(after, '20160613'), 'DTSTART', noZone('DTSTART', '20160613T150000'));
    const [was, is] = [before, after].map(blocks => linesOf(editedOn(blocks, '20160620'), 'DTSTART', 'DTEND', 'DURATION'));
    check('the occurrence at 13:00 in Tokyo has the start and end it had', is.length > 0 && was.join() === is.join(), is.map(line => shownLine(line)).join(' and ') || 'not stored');
  },

  async one({ client, calendarUrl, zone }, record, title) {
    const { before, after } = await floatIt(client, record, { occurrence: '2016-06-13T03:00:00Z' });
    const edited = after.filter(isOccurrence);
    check('one occurrence is stored on its own', edited.length === 1, `${edited.length}`);
    checkLine('it starts at 13:00 with no zone', edited[0], 'DTSTART', noZone('DTSTART', '20160613T130000'));
    checkLine('its RECURRENCE-ID is still at 13:00 in Sydney', edited[0], 'RECURRENCE-ID', inSydney('RECURRENCE-ID', '20160613T130000'));
    checkUntouched('the series is unchanged but for its number and stamps', ...[before, after].map(blocks => blocks.find(block => !isOccurrence(block))));

    const rows = (await rowsListed(client, calendarUrl, '2016-06-01', '2016-06-30'))?.filter(row => row.title === title);
    if (rows === undefined) return;
    const shown = rows.map(({ start, floating }) => `${start}${floating ? ' floating' : ''}`).sort();
    const expected = ['20160606', '20160613', '20160620', '20160627'].map(day => (day === '20160613' ? '2016-06-13T13:00:00 floating'
      : clockShown(inSydney('DTSTART', `${day}T130000`), zone))).sort();
    check('list_calendar_events lists each of the four occurrences once', shown.join() === expected.join(), publishable(shown.join(', ') || 'none'));
  },

  async later({ client, calendarUrl }, record, title) {
    const { before, after } = await floatIt(client, record, { fromOccurrence: '2016-06-20T03:00:00Z' });
    const others = (await fetchResources(calendarUrl))
      .filter(({ href, data }) => pathOf(href) !== pathOf(record.url) && recordBlocks(data).some(block => titleOf(block) === title));
    check('one new record is stored', others.length === 1, `${others.length}`);
    const rulesTwo = block => /^RRULE:(?=.*\bFREQ=WEEKLY\b)(?=.*\bCOUNT=2\b)(?!.*UNTIL)/.test(prop(block, 'RRULE') ?? '');
    const startsOf = async url => (await expansionOf(calendarUrl, url, FLOAT_WINDOW)).blocks.map(block => valueOf(prop(block, 'DTSTART'))).sort().join(', ');
    const checkStarts = (label, starts, expected) => check(label, starts === expected.join(', '), publishable(starts || 'none'));

    const original = after.find(block => !isOccurrence(block));
    const wasStart = prop(before.find(block => !isOccurrence(block)), 'DTSTART');
    checkLine('the original still starts at 13:00 in Sydney', original, 'DTSTART', wasStart);
    check('the original repeats weekly, twice', rulesTwo(original), shownLine(prop(original, 'RRULE') ?? 'RRULE:(none)'));
    checkStarts('the server expands the original to its first two occurrences', await startsOf(record.url), ['20160606T030000Z', '20160613T030000Z']);
    if (others.length !== 1) return;
    const url = abs(others[0].href);
    const { text: stored } = await readRecord({ url });
    console.log('  The new record:');
    printSeed('', stored);
    const [event] = recordBlocks(stored);
    checkLine('the new record starts at the third occurrence, at 13:00 with no zone', event, 'DTSTART', noZone('DTSTART', '20160620T130000'));
    check('the new record repeats weekly, twice', rulesTwo(event), shownLine(prop(event, 'RRULE') ?? 'RRULE:(none)'));
    // The server's expansion gives a clock with no zone as UTC.
    checkStarts('the server expands the new record to two occurrences', await startsOf(url), ['20160620T130000Z', '20160627T130000Z']);
  },
};
const FLOAT_WINDOW = { startMs: Date.parse('2016-06-01'), endMs: Date.parse('2016-07-15') };

async function runFloat328(client, calendarUrl, zone) {
  if (!await areNew(calendarUrl, SEEDS_FLOAT328)) return;
  try {
    for (const seed of SEEDS_FLOAT328) {
      await section(seed.title, async () => {
        const record = await writeSeed(calendarUrl, seed);
        if (record !== undefined) await FLOAT_STEPS[seed.word]({ client, calendarUrl, zone }, record, seed.title);
      });
    }
  } finally {
    console.log('\nThe records are LEFT IN PLACE. To remove the calendar, with everything in it, scheduling off:');
    printCleanupCommand();
    console.log(`\n${checksMade - failures()} PASS, ${failures()} FAIL`);
  }
}

// --- received: this server's own answers, edits and deletes of a repeating invitation. SENDS MAIL.

const MAIL_GAP_MS = 10_000;

/** What a tool's answer says in words: an answer to an invitation comes as JSON, which lists this
 *  account's addresses, so of that only the names of its fields and its other strings are kept. */
function wordsOf(message) {
  const end = message.lastIndexOf('}') + 1;
  try {
    const { answered, unconfirmed, ...rest } = JSON.parse(message.slice(0, end));
    const failure = unconfirmed?.failure;
    const isUnchanged = rest.unchanged === true;
    return {
      fields: [...(answered ? [`answered (${[answered].flat().length})`] : []), ...(unconfirmed ? ['unconfirmed'] : []),
        ...Object.entries(rest).map(([name, value]) => (typeof value === 'number' ? `${name} (${value})` : name))],
      // `unconfirmed` also holds the stored record, which names people.
      outcome: failure !== undefined ? splitOutcome({ message: failure }) : isUnchanged ? 'nothing written' : answered ? 'done' : 'unrecognised',
      result: failure !== undefined ? undefined : isUnchanged ? 'unchanged' : answered && 'answered',
      said: [failure, ...Object.values(rest), message.slice(end)].filter(value => typeof value === 'string').join(' '),
    };
  } catch {
    return { said: message };
  }
}

const STAMPS_OF = block => STAMPS.map(name => valueOf(prop(block, name)) ?? 'none').join();
/** What is stored of an invitation, but for who is in it; `before` holds the blocks to compare stamps with. */
function printInvitation(when, blocks, before) {
  if (blocks === undefined) return measured(`${when}, the record`, 'gone');
  const perBlock = (label, say) => measured(`${when}, ${label} per block`, blocks.map(say).join(' | '));
  const series = seriesBlock(blocks);
  measured(`${when}, event blocks`, blocks.length);
  for (const block of blocks) console.log(`  ${timesOf(block)}  ${titleLine(block)}`);
  measured(`${when}, rule`, linesNamed(series?.lines ?? [], 'RRULE').map(line => shownLine(line)).join(' and ') || 'none');
  measured(`${when}, exclusions`, blocks.flatMap(block => linesNamed(block.lines, 'EXDATE')).map(line => shownLine(line)).join(', ') || 'none');
  perBlock('SEQUENCE', numberIn);
  perBlock('this account\'s answer', ({ lines }) => linesNamed(lines, 'ATTENDEE')
    .filter(line => ownAddresses.has((wholeValue(line) ?? '').replace(/^mailto:/i, '').toLowerCase()))
    .map(line => /;PARTSTAT=([\w-]+)/i.exec(line)?.[1] ?? 'no PARTSTAT').join('+') || 'not listed');
  perBlock('free/busy', block => (/^(OPAQUE|TRANSPARENT)$/.exec(valueOf(prop(block, 'TRANSP')) ?? '')?.[0] ?? 'none stored'));
  perBlock('reminders', block => `${block.alarms.length}, ${triggersOf(block).filter(trigger => trigger === '-PT47M').length} of them the probe's`);
  if (before) {
    perBlock('stamps', (block) => {
      const was = before.find(other => editedKey(other) === editedKey(block));
      return was === undefined ? `a new block, ${STAMPS_OF(block) === STAMPS_OF(seriesBlock(before)) ? 'the series\' stamps' : 'stamps of its own'}`
        : STAMPS_OF(was) === STAMPS_OF(block) ? 'as they were' : 'moved';
    });
  }
  return undefined;
}

async function runReceived(client, calendarUrl) {
  const own = await calendarAddresses(calendarUrl);
  const me = await ownAddress();
  ownAddresses = new Set(own.map(address => address.toLowerCase()));
  const isListed = ownAddresses.has(me.replace(/^mailto:/i, '').toLowerCase());
  check('the address invited is one of the calendar\'s own', isListed);
  if (!isListed) return;

  // Six weeks out: the server can send nothing for an event that has ended.
  const first = addDays(msDate(Date.now()), 42);
  const [plain, movedOne] = [1, 4].map(weeks => ({ occurrence: isoOf(keyOf(onDay('DTSTART', addDays(first, 7 * weeks)))) }));
  const series = { series: true };
  const [respond, update, remove] = ['respond_to_calendar_event', 'update_calendar_event', 'delete_calendar_event'];
  const reminders = { reminders: [{ amount: 47, unit: 'minutes' }], replaceReminders: true };
  const free = { transparency: 'free' };
  const [accepted, declined] = ['ACCEPTED', 'DECLINED'];
  const titled = name => `MCP-146 recv ${name} ${RUN}`;

  /** Name, what is called, the tool, its arguments, and this account's answer beforehand. */
  const cases = [
    ['R01', 'accept, the series', respond, { ...series, response: 'accepted' }],
    ['R02', 'decline, the series', respond, { ...series, response: 'declined' }],
    ['R03', 'accept, one plain occurrence', respond, { ...plain, response: 'accepted' }],
    ['R04', 'decline, the occurrence the organiser moved', respond, { ...movedOne, response: 'declined' }],
    ['R05', 'tentative, one plain occurrence of an accepted series', respond, { ...plain, response: 'tentative' }, accepted],
    ['R06', 'only the reminders, one occurrence', update, { ...plain, ...reminders }],
    ['R07', 'only the reminders, the series', update, { ...series, ...reminders }],
    ['R08', 'only free/busy, one occurrence', update, { ...plain, ...free }],
    ['R09', 'only free/busy, the series', update, { ...series, ...free }],
    ['R10', 'the title of the series, to be refused', update, { ...series, title: `MCP-146 recv R10 changed ${RUN}` }],
    ['R11', 'the reminders from one occurrence on, to be refused', update, { fromOccurrence: plain.occurrence, ...reminders }],
    ['R12', 'delete a plain occurrence, series unanswered', remove, plain],
    ['R13', 'delete the occurrence the organiser moved, series unanswered', remove, movedOne],
    ['R14', 'delete a plain occurrence, series accepted', remove, plain, accepted],
    ['R15', 'delete a plain occurrence, series declined', remove, plain, declined],
    ['R16', 'the control: delete a plain occurrence with notify: false, series accepted, which must mail nobody', remove, { ...plain, notify: false }, accepted],
    ['R17', 'delete the series, unanswered', remove, series],
    ['R18', 'delete the series, accepted', remove, series, accepted],
    ['R19', 'the control: delete the series with notify: false, accepted, which must mail nobody', remove, { ...series, notify: false }, accepted],
  ];

  let stopped = false;
  let lastEnded = -Infinity;
  const startedAt = new Date().toISOString();
  const called = [];
  await withCases(calendarUrl, async (raw, runCase) => {
    for (const [name, what, tool, args, answered] of cases) {
      if (stopped) break;
      // Only a case that ran to its end, on a server that answered, lets the next one mail.
      stopped = true;
      await runCase(`${name}. ${what}`, `recv-${name}`, RAW_ZONE_DEFINITION, movedInvite(`recv-${name}`, titled(name), first, me, answered), async (record) => {
        const { text: was } = await raw.read(record);
        const before = recordBlocks(was);
        printInvitation('before', before);
        // Replies are told apart by when they came, to the second.
        await new Promise(resolve => setTimeout(resolve, Math.max(0, lastEnded + MAIL_GAP_MS - Date.now())));
        const at = new Date().toISOString();
        const answer = await callThatMails(client, raw, tool, args, record);
        lastEnded = Date.now();
        const words = wordsOf(answer.message);
        const outcome = answer.failed || !words.outcome ? splitOutcome(answer) : words.outcome;
        called.push([name, at, args.notify === false ? 'notify: false' : 'notify not passed', outcome, titled(name)]);
        measured('called at', `${at}, ${clockIn(Date.parse(at), RAW_ZONE)} in ${RAW_ZONE}`);
        if (outcome === 'no answer') return;
        measured('the tool\'s answer', ['done', 'nothing written'].includes(outcome) ? outcome : `${outcome}: ${firstSentence(words.said)}`);
        if (words.fields) measured('the fields of its answer', publishable(words.fields.join(', ')));
        sayMail({ message: words.said, result: words.result });

        const got = await dav('GET', record.url);
        if (!succeeded(got) && got.status !== 404) throw new Error(`GET of the record after the call answered ${outcomeOf(got)}`);
        const isThere = got.status !== 404;
        printInvitation('after', isThere ? recordBlocks(got.text) : undefined, before);
        if (['R10', 'R11'].includes(name)) check(`${name}: refused`, outcome === 'refused');
        if (outcome === 'refused') check(`${name}: the record is as it was, as a refusal means`, isThere && got.text === was);
        stopped = false;
      });
    }
  });
  if (stopped) check('every case was run', false, `the phase stopped after ${called.length} of ${cases.length} calls`);
  if (!called.length) return;
  console.log(`\nRun stamp ${RUN}. The calls, each about a title of its own:`);
  for (const [name, at, notify, outcome, title] of called) console.log(`  ${name}  ${at}  ${title}  (${notify}, ${outcome})`);
  console.log('To read what was mailed, with this prefix as spelled; a bounce can lag:');
  console.log(`  ${SCRIPT} mail ${startedAt} "MCP-146 recv "`);
  console.log('To remove the calendar, with everything in it, mailing nobody:');
  printCleanupCommand();
}

// --- dump: the records a person made in the web app, in full. Read-only.

/** A line that names a person can hold a real name, so it is not only redacted. */
// This server's own UIDs have the shape of an address, which the redaction would hide.
const dumpLine = line => (/^UID:[\w-]+@fastmail-mcp$/.test(line) ? line : redact(line));
const dumpLines = data => unfold(data).split('\n').map(line => (/^(ORGANIZER|ATTENDEE)[;:]/i.test(line) ? shownPerson(line) : dumpLine(line))).join('\n');

async function runDump(calendarUrl) {
  ownAddresses = new Set((await calendarAddresses(calendarUrl)).map(address => address.toLowerCase()));
  const window = { startMs: DUMP_FROM, endMs: DUMP_TO };
  const found = (await fetchResources(calendarUrl)).map(record => ({ ...record, title: titleOf(recordBlocks(record.data)[0]) }))
    .filter(({ title }) => /^mcp-146 app/i.test(title));
  check('the calendar holds a record titled "MCP-146 app..."', found.length > 0, `${found.length} found`);
  if (!found.length) return;
  const expanded = await fetchResources(calendarUrl, window);
  for (const { href, data, title } of found) {
    await section(`${redact(title)}: ${recordBlocks(data).length} event block(s) stored`, () => {
      console.log(dumpLines(data));
      const listed = expanded.find(other => pathOf(other.href) === pathOf(href));
      console.log(`\nExpanded by the server over ${utcStamp(window.startMs)} to ${utcStamp(window.endMs)}: ` +
        (listed ? `${recordBlocks(listed.data).length} event block(s)\n${dumpLines(listed.data)}` : 'nothing listed'));
    });
  }
}

// --- read: what this server's own reads give for those records. Read-only.

const shownNative = native => Object.entries(native).map(([name, value]) => `${name} ${publishable(value)}`).join(', ');
/** One list row, by an allow-list that leaves out its id, its url and everything a person can type but the title. */
const shownRow = row => [
  publishable(row.title), `start ${publishable(row.start ?? 'none')}`, `end ${publishable(row.end ?? 'none')}`,
  `floating ${yesNo(row.floating)}`, `endFloating ${yesNo(row.endFloating)}`, ...(row.native ? [`native (${shownNative(row.native)})`] : []),
  `recurrenceId ${publishable(row.recurrenceId ?? 'none')}`, `isRecurring ${yesNo(row.isRecurring)}`,
  `rule ${yesNo(row.recurrenceRule ?? row.unparsedRecurrenceRule)}`,
  ...['unresolvedTimeZone', 'unresolvedEndTimeZone'].filter(name => row[name] !== undefined).map(name => `${name} ${publishable(row[name])}`),
  ...['malformedStructure', 'unreadable'].filter(name => row[name] !== undefined).map(name => `${name} ${yesNo(row[name])}`),
].join('  ');

/** A tool's error, also without the ids and record names that `publishable` leaves when they are not quoted. */
function shownError(message, { id, url } = {}) {
  const known = [url, id].filter(Boolean).reduce((said, value) => said.replaceAll(value, '<id>'), message);
  return scrubbed(known).replace(/[^\s"'<>()/]+\.ics\b/gi, '<id>').replace(/[\da-f]{8}(?:-[\da-f]{4}){3}-[\da-f]{12}/gi, '<id>')
    .replace(/\bmcp-146-[\w.%-]+/gi, '<id>').slice(0, 1000);
}

function shownRead({ start, end, floating, participants = [] }) {
  const having = wanted => participants.filter(({ status = 'NEEDS-ACTION' }) => status.toUpperCase() === wanted).length;
  return `read: start ${publishable(start ?? 'none')} end ${publishable(end ?? 'none')} floating ${yesNo(floating)}, ` +
    `participants: ${participants.length} (${having('ACCEPTED')} accepted, ${having('NEEDS-ACTION')} not answered)`;
}

/** Every row listed from one date to another, both included; undefined, having said so, when the list is refused. */
async function rowsListed(client, calendarUrl, startDate, endDate) {
  const rows = [];
  for (let position = 0; position !== undefined;) {
    const answer = await callTool(client, 'list_calendar_events', { calendarId: calendarUrl, startDate, endDate, limit: 100, position });
    if (answer.failed) {
      check('list_calendar_events gave the window', false, shownError(answer.message));
      return undefined;
    }
    rows.push(...jsonOf(answer.message));
    // A line break inside the JSON is escaped, so these are the lines after it.
    console.log(`"Note:" lines after the rows from position ${position}: ${answer.message.split('\n').filter(line => line.startsWith('Note:')).length}`);
    const next = /^[^\n]*? nextPosition: (\d+)/.exec(answer.message)?.[1];
    position = next && Number(next);
  }
  return rows;
}

/** How the tools show the moment a stored date line names: a clock with no zone as it is, any other on the
 *  clock of `zone`. Undefined for a time that does not exist, and for a zone this probe cannot read. */
function clockShown(line, zone) {
  const value = valueOf(line);
  if (Number.isNaN(wallMs(value)) || isoOf(value).replace(/[-:Z]/g, '') !== value.replace('Z', '')) return undefined;
  if (value.length === 8 || formOf(line) === 'floating') return isoOf(value).replace('Z', '');
  try {
    return clockIn(wallMs(keyOf(line)), zone);
  } catch {
    return undefined;
  }
}
/** Whether a tool's time is that clock. One in the second pass of a repeated hour has an offset after it. */
const isShownAs = (time, clock) => clock !== undefined && time?.slice(0, 19) === clock;

/** The stored records with a title as `dump` wants. */
const appRecords = async calendarUrl => (await fetchResources(calendarUrl))
  .filter(({ data }) => recordBlocks(data).some(block => /^mcp-146 app/i.test(titleOf(block))));

/** The window's rows of `records` and of every event with a row titled as `dump` wants, so that an occurrence
 *  given another title is still counted; undefined when the list is refused. */
async function appRows(client, calendarUrl, records) {
  const rows = await rowsListed(client, calendarUrl, READ_FROM, READ_TO);
  if (rows === undefined) return undefined;
  const wanted = new Set(rows.filter(({ title }) => /^mcp-146 app/i.test(title)).map(({ url }) => url));
  check('list_calendar_events lists a row titled "MCP-146 app..."', wanted.size > 0, `${wanted.size} event(s) from ${READ_FROM} to ${READ_TO}`);
  const stored = new Set(records.map(({ href }) => pathOf(href)));
  return rows.filter(({ url }) => wanted.has(url) || stored.has(pathOf(url)));
}

/** The edited occurrences of `records`, each with its name and start as the tools show them; `start` is
 *  undefined where this probe cannot read one of the two. */
const storedEdits = (records, zone) => records.flatMap(({ href, data }) => recordBlocks(data).filter(isOccurrence).map((block) => {
  const [name, clock] = ['RECURRENCE-ID', 'DTSTART'].map(line => clockShown(prop(block, line), zone));
  // One marked so is shown as all-day.
  const start = prop(block, 'SHOW-WITHOUT-TIME') === undefined ? clock : clock?.slice(0, 10);
  return { path: pathOf(href), title: titleOf(block), name, start: name && start };
}));

/** Check that each edited occurrence stored with a start in the window has one row, at that start: a row that
 *  is missing is not seen by comparing the rows there are. */
function checkEdited(records, rows, zone) {
  const edited = storedEdits(records, zone);
  const isInWindow = ({ start }) => start !== undefined && start.slice(0, 10) >= READ_FROM && start.slice(0, 10) <= READ_TO;
  const expected = edited.filter(isInWindow).map(one =>
    ({ ...one, listed: rows.filter(row => pathOf(row.url) === one.path && isShownAs(row.recurrenceId, one.name)) }));
  const faults = expected.filter(({ start, listed }) => listed.length !== 1 || !isShownAs(listed[0].start, start));
  check('every edited occurrence stored with a start in the window has one row, at that start', faults.length === 0, `${expected.length} compared`);
  for (const { title, name, start, listed } of faults) {
    console.log(`  ${publishable(title)}, occurrence ${name}, stored to start at ${start}: ` +
      (listed.length ? `listed at ${listed.map(row => publishable(row.start ?? 'no start')).join(' and ')}` : 'no row'));
  }
  const unread = edited.filter(({ start }) => start === undefined).length;
  if (unread) console.log(`Left out: ${unread} edited occurrence(s) whose stored start or name this probe cannot read.`);
}

const isUnder = (calendarUrl, url) => {
  const parent = new URL('.', abs(url)).href;
  return isMinted(parent) && pathOf(parent) === pathOf(calendarUrl.replace(/\/*$/, '/'));
};

/** Read one row's occurrence and say which of `rivals`, the rows listed for it, the answer matches;
 *  gives what went wrong, if anything. */
async function readRow({ client, calendarUrl }, row, rivals) {
  if (!isUnder(calendarUrl, row.url)) return 'its url is not in this calendar, so it was not read';
  const answer = await callTool(client, 'get_calendar_event', { eventId: row.url, occurrence: row.recurrenceId });
  if (answer.failed) {
    console.log(`  error: ${shownError(answer.message, row)}`);
    return 'get_calendar_event refused it';
  }
  const event = jsonOf(answer.message);
  const matching = rivals.filter(rival => ['start', 'end', 'floating'].every(name => rival[name] === event[name]));
  const numbers = matching.map(({ number }) => number).join(', ') || 'none';
  console.log(`  ${shownRead(event)}`);
  console.log(`  start, end and floating match this row: ${yesNo(matching.includes(row))}` +
    (rivals.length > 1 ? `; of the ${rivals.length} rows for this occurrence, the read matches: ${numbers}` : ''));
  return matching.length ? undefined : 'what get_calendar_event read matches no row listed for it';
}

/** `rows` in groups that share what `keyOfRow` gives. */
function grouped(rows, keyOfRow) {
  const groups = new Map();
  for (const row of rows) groups.set(keyOfRow(row), [...(groups.get(keyOfRow(row)) ?? []), row]);
  return groups;
}

async function readRows(context, listed) {
  const rows = listed.map((row, i) => ({ ...row, number: i + 1 }));
  // The first occurrence, unedited, has no recurrenceId.
  const whenOf = ({ recurrenceId, start }) => recurrenceId ?? start ?? 'no start';
  const occurrenceOf = row => JSON.stringify([row.url, whenOf(row)]);
  const occurrences = grouped(rows, occurrenceOf);
  const faults = [];
  let reads = 0;
  for (const row of rows) {
    console.log(`\nrow ${row.number}: ${shownRow(row)}`);
    if (row.recurrenceId === undefined) continue;
    reads++;
    const fault = await readRow(context, row, occurrences.get(occurrenceOf(row)));
    if (fault) faults.push(`row ${row.number}, ${publishable(row.title)}, occurrence ${publishable(row.recurrenceId)}: ${fault}`);
  }

  console.log('\nRows listed, by title and local date:');
  const byDate = grouped(rows, ({ title, start }) => `${publishable(title)}, ${start?.slice(0, 10) ?? 'no start'}`);
  for (const [name, { length }] of byDate) console.log(`  ${name}: ${length}`);
  console.log('');
  const repeated = [...occurrences.values()].filter(({ length }) => length > 1);
  check('no event has two rows under one recurrenceId', repeated.length === 0, `${occurrences.size} occurrence(s) compared`);
  for (const same of repeated) console.log(`  rows ${same.map(({ number }) => number).join(', ')}: ${publishable(same[0].title)}, occurrence ${publishable(whenOf(same[0]))}`);
  for (const fault of faults) check(fault, false);
  if (!reads) console.log('No row has a recurrenceId, so nothing was read with get_calendar_event.');
  else if (!faults.length) check('every read of a row with a recurrenceId matches a row listed for that occurrence', true, `${reads} read`);
}

async function runRead() {
  const calendarUrl = await theCollection();
  if (calendarUrl === undefined) return;
  const client = createClient({ env: process.env });
  try {
    await client.init();
    const tool = (await client.list()).tools.find(({ name }) => name === 'get_calendar_event');
    // A build without it would drop it and read the series instead.
    const isTaken = 'occurrence' in (tool?.inputSchema?.properties ?? {});
    check('the built server\'s get_calendar_event takes occurrence', isTaken, isTaken ? '' : 'no call was made: build a version that has it first');
    const zone = isTaken ? await configuredZoneOf(client) : undefined;
    if (zone === undefined) return;
    const records = await appRecords(calendarUrl);
    const rows = await appRows(client, calendarUrl, records);
    if (rows?.length) await readRows({ client, calendarUrl }, rows);
    if (rows) checkEdited(records, rows, zone);
  } finally {
    client.close();
  }
}

// --- retitle: one occurrence on floating time in a series that is not, in a time zone in one that is, or named with no zone in one that has one,
// given another title through this server's tool, and its own title back. CAN SEND MAIL.

/** The names of the fields in which two rows or reads differ. */
const fieldsDiffering = (a, b) => [...new Set([...Object.keys(a), ...Object.keys(b)])]
  .filter(name => JSON.stringify(a[name]) !== JSON.stringify(b[name]));

/** What get_calendar_event gives for the event of a row, or for one occurrence of it; undefined, having said so, when it is refused. */
async function readEvent(client, row, occurrence) {
  const answer = await callTool(client, 'get_calendar_event', { eventId: row.url, ...(occurrence === undefined ? {} : { occurrence }) });
  if (!answer.failed) return jsonOf(answer.message);
  check(`get_calendar_event read the ${occurrence === undefined ? 'series' : 'occurrence'}`, false, shownError(answer.message, row));
  return undefined;
}

/** The day as it stands, with the one occurrence to retitle, of the title given if one was; undefined, having said why,
 *  when there is not exactly one or its title could not be put back. */
async function findRetitled(client, calendarUrl, zone) {
  const rows = await rowsListed(client, calendarUrl, RETITLE_DAY, RETITLE_DAY);
  if (rows === undefined) return undefined;
  const candidates = [];
  const isTimed = ({ start }) => start?.includes('T');
  for (const [, listed] of grouped(rows.filter(({ url, recurrenceId }) => recurrenceId !== undefined && isUnder(calendarUrl, url)), ({ url }) => url)) {
    const series = await readEvent(client, listed[0]);
    if (series === undefined) return undefined;
    const names = recordBlocks((await readRecord(listed[0])).text).filter(isOccurrence).map(block => prop(block, 'RECURRENCE-ID')).filter(line => formOf(line) === 'floating');
    const isNamedApart = row => names.some(line => isShownAs(row.recurrenceId, clockShown(line, zone)));
    candidates.push(...listed.filter(row => (series.floating ? !row.floating && isTimed(row) : row.floating || isNamedApart(row))));
  }
  for (const row of candidates) console.log(`  ${shownRow(row)}`);
  const found = candidates.filter(({ title }) => RETITLE_TITLE === undefined || title === RETITLE_TITLE);
  const titled = RETITLE_TITLE === undefined ? '' : ` titled ${JSON.stringify(RETITLE_TITLE)}`;
  check(`${RETITLE_DAY} has exactly one occurrence${titled} on floating time in a series that is not, in a time zone in one that is, or named with no zone in one that has one`, found.length === 1,
    `${found.length || 'none'} of ${rows.length} row(s) listed`);
  if (found.length !== 1) return undefined;
  const [row] = found;
  const isClean = !row.title.endsWith(RETITLE_SUFFIX);
  check('its title is not one a stopped run left', isClean, isClean ? '' : `take ${JSON.stringify(RETITLE_SUFFIX)} off it first`);
  // The title must go back as stored: a listing shows "Untitled" for none, and the tool trims a title it writes.
  const stored = recordBlocks((await readRecord(row)).text).filter((block) => {
    const start = prop(block, 'DTSTART');
    return isOccurrence(block) && start !== undefined && formOf(start) === (row.floating ? 'floating' : 'TZID') && isShownAs(row.start, clockShown(start, zone));
  }).map(titleOf);
  const canPutBack = stored.length === 1 && stored[0] !== '' && stored[0] === stored[0].trim() && stored[0] === row.title;
  check('the stored occurrence has a title, with no space at either end, and the row shows it', canPutBack,
    canPutBack ? '' : `so it could not be put back as stored; ${stored.length} stored occurrence(s) start on that clock`);
  const read = await readEvent(client, row, row.recurrenceId);
  if (!isClean || !canPutBack || read === undefined) return undefined;
  console.log(`  ${shownRead(read)}`);
  const isSame = ['title', 'start', 'end', 'floating'].every(name => read[name] === row[name]);
  check('get_calendar_event gives the title, start, end and floating of the row', isSame);
  return isSame ? { row, read, others: rows.filter(other => other !== row) } : undefined;
}

async function setTitle(client, row, title) {
  const answer = await callThatMails(client, { read: readRecord }, 'update_calendar_event', { occurrence: row.recurrenceId, title }, row);
  const outcome = splitOutcome(answer);
  check('update_calendar_event made the change', outcome === 'done', outcome);
  console.log(`  its answer: ${shownError(answer.message, row)}`);
  sayMail(answer);
}

/** Compare the day with how it stood in `before`, where nothing but the occurrence's title may differ.
 *  Gives whether both tools show `title` on it. */
async function checkDay(client, calendarUrl, before, title) {
  const rows = await rowsListed(client, calendarUrl, RETITLE_DAY, RETITLE_DAY);
  const read = await readEvent(client, before.row, before.row.recurrenceId);
  if (rows === undefined || read === undefined) return false;
  const isIt = ({ url, recurrenceId }) => url === before.row.url && recurrenceId === before.row.recurrenceId;
  const mine = rows.filter(isIt);
  for (const row of mine) console.log(`  ${shownRow(row)}`);
  console.log(`  ${shownRead(read)}`);
  check('one row is listed for that recurrenceId', mine.length === 1, `${mine.length} listed`);
  const seen = [...mine.map(row => ['the row', before.row, row]), ['the read', before.read, read]];
  for (const [what, was, is] of seen) {
    check(`${what} has the title ${JSON.stringify(publishable(title))}`, is.title === title);
    const changed = fieldsDiffering(was, is).filter(name => name !== 'title');
    check(`${what} has the start, end, floating and every other field it had`, changed.length === 0, changed.length ? `differs in ${changed.join(', ')}` : '');
  }
  const others = rows.filter(row => !isIt(row));
  check('every other row of the day is unchanged', JSON.stringify(others) === JSON.stringify(before.others), `${before.others.length} before, ${others.length} now`);
  return mine.length === 1 && seen.every(([, , is]) => is.title === title);
}

async function runRetitle(client, calendarUrl, zone) {
  ownAddresses = new Set((await calendarAddresses(calendarUrl)).map(address => address.toLowerCase()));
  console.log(`\nStep 0. ${RETITLE_DAY} as it stands`);
  const before = await findRetitled(client, calendarUrl, zone);
  if (before === undefined) {
    console.error('\nStopping: nothing was written.');
    return;
  }
  const { title } = before.row;
  const startedAt = new Date().toISOString();
  console.log('\nStep 1. Give the occurrence another title');
  // Outside the `try`: this throws only when a guard stopped it before the call.
  await setTitle(client, before.row, title + RETITLE_SUFFIX);
  try {
    console.log('\nStep 2. Read the day again');
    await checkDay(client, calendarUrl, before, title + RETITLE_SUFFIX);
  } finally {
    let isBack = false;
    // A server of its own, since the first may be what failed.
    const second = createClient({ env: process.env });
    try {
      await section('Step 3. Put the title back, whatever the steps before found', async () => {
        await second.init();
        await setTitle(second, before.row, title);
      });
      await section('Step 4. Read the day once more', async () => {
        isBack = await checkDay(second, calendarUrl, before, title);
      });
    } finally {
      second.close();
    }
    if (!isBack) console.error(`\nThe title was not shown to be back. If it still ends in ${JSON.stringify(RETITLE_SUFFIX)}, take that off in the web app, which can mail the invented guests again.`);
    if (/^mcp-146 /i.test(title)) {
      console.log('\nTo read what was mailed; a bounce can lag:');
      console.log(`  ${SCRIPT} mail ${startedAt} ${JSON.stringify(title.slice(0, 'mcp-146 '.length))}`);
    }
  }
}

async function runWrites() {
  const calendarUrl = await theCollection();
  if (calendarUrl === undefined) {
    console.error('\nStopping: nothing was written.');
    return;
  }
  if (MODE === 'raw') return runRaw(calendarUrl);
  if (MODE === 'raw5') return runRaw5(calendarUrl);
  if (MODE === 'raw6') return runRaw6(calendarUrl);
  if (MODE === 'raw7') return runRaw7(calendarUrl);
  if (MODE === 'raw8') return runRaw8(calendarUrl);
  if (MODE === 'raw9') return runRaw9(calendarUrl);
  if (MODE === 'guests2') return runGuests2(calendarUrl);
  if (MODE === 'answers') return runAnswers(calendarUrl);
  if (MODE === 'utc') return runUtc(calendarUrl);
  if (MODE === 'seed328') return runSeeds(calendarUrl, SEEDS_328);
  if (MODE === 'seed328b') return runSeeds(calendarUrl, SEEDS_328B);
  if (MODE === 'seed328c') return runSeeds(calendarUrl, SEEDS_328C);
  if (MODE === 'seed328d') return runSeeds(calendarUrl, SEEDS_328D);
  if (MODE === 'seed328e') return runSeeds(calendarUrl, SEEDS_328E);
  if (MODE === 'seed328f') return runSeeds(calendarUrl, SEEDS_328F);
  if (MODE === 'seed343') return runSeeds(calendarUrl, SEEDS_343);
  if (MODE === 'seed343b') return runSeeds343b(calendarUrl);
  if (MODE === 'dump') return runDump(calendarUrl);
  if (MODE === 'invite') return runInvite(calendarUrl);
  if (MODE === 'invite3') return runInvite3(calendarUrl);
  const client = createClient({ env: process.env });
  try {
    await client.init();
    const { tools } = await client.list();
    const update = tools.find(t => t.name === 'update_calendar_event');
    const remove = tools.find(t => t.name === 'delete_calendar_event');
    if (MODE === 'split' && ![update, remove].every(tool => 'fromOccurrence' in (tool?.inputSchema?.properties ?? {}))) {
      check('the built server\'s update_calendar_event and delete_calendar_event take fromOccurrence', false, 'no call was made: build a version that has it first');
      return;
    }
    // An argument a build does not know is dropped, and `notify` dropped would mail.
    if (MODE === 'guests') {
      const lacking = tools.filter(({ name }) => /^(create|update|delete)_calendar_event$/.test(name))
        .filter(({ name, inputSchema }) => [
          'notify', ...(name === 'delete_calendar_event' ? [] : ['participants', 'recurrenceRule']),
          ...(name === 'create_calendar_event' ? [] : ['occurrence', 'fromOccurrence', 'series']),
        ].some(argument => !(argument in (inputSchema?.properties ?? {}))));
      if (lacking.length) {
        check('the built server\'s calendar tools take every argument this phase passes', false, 'no call was made: build a version that has them first');
        return;
      }
    }
    if (MODE === 'received') {
      const lacking = Object.entries({
        respond_to_calendar_event: ['response', 'occurrence', 'series'],
        update_calendar_event: ['occurrence', 'series', 'fromOccurrence', 'reminders', 'replaceReminders', 'transparency'],
        delete_calendar_event: ['occurrence', 'series', 'notify'],
      }).flatMap(([name, wanted]) => {
        const has = tools.find(tool => tool.name === name)?.inputSchema?.properties ?? {};
        return wanted.filter(argument => !(argument in has)).map(argument => `${name} ${argument}`);
      });
      if (lacking.length) {
        check('the built server\'s calendar tools take every argument this phase passes', false, `no call was made, for want of ${lacking.join(', ')}: build a version that has them first`);
        return;
      }
    }
    // Without it a delete would take the whole series.
    if (MODE === 'delete1' && !('occurrence' in (remove?.inputSchema?.properties ?? {}))) {
      check('the built server\'s delete_calendar_event takes occurrence', false, 'no call was made: build a version that has it first');
      return;
    }
    // A build without `occurrence` would drop it and act on the whole series, and one without
    // `series` numbers and stamps a record by other rules than those `tool` checks.
    const needed = ['occurrence', ...({ tool: ['series'], float328: ['series', 'fromOccurrence'] }[MODE] ?? [])];
    const missing = needed.filter(name => !(name in (update?.inputSchema?.properties ?? {})));
    check(`the built server's update_calendar_event takes ${needed.join(' and ')}`, missing.length === 0,
      missing.length ? `no ${missing.join(' or ')}: build a version that has it first` : '');
    const zone = await configuredZoneOf(client);
    if (missing.length || zone === undefined) {
      console.error('\nStopping: nothing was written.');
      return;
    }
    await { tool: runTool, app: runApp, raw2: runRaw2, raw3: runRaw3, raw4: runRaw4, split: runSplit, delete1: runDelete1, guests: runGuests, received: runReceived, retitle: runRetitle, float328: runFloat328 }[MODE](client, calendarUrl, zone);
  } finally {
    client.close();
  }
}

// --- mail: what Fastmail mailed for events a person changed in the web app -------------------

const MAIL_READS = ['Email/query', 'Email/get', 'Email/parse'];
const GUEST_DOMAIN = 'guests.invalid';

/** An error whose message this probe wrote: any other can quote a response, so only its kind shows. */
class MailReadError extends Error {}
const mailErrorText = err => (err instanceof MailReadError ? err.message
  : /^(session|download|JMAP|non-JSON response) \d+/.exec(err?.message ?? '')?.[0] ?? err?.name ?? 'an error');

/** Who an address is; none is ever printed. */
function mailRole(address) {
  const bare = address.replace(/^mailto:/i, '').toLowerCase();
  if (GIVEN_GUESTS.includes(bare)) return `<given guest ${GIVEN_GUESTS.indexOf(bare) + 1}>`;
  if (bare === `mcp146-a@${GUEST_DOMAIN}`) return 'a';
  if (bare === `mcp146-b@${GUEST_DOMAIN}`) return 'b';
  const guest = /^guest-([abc])@\w+\.probe\.invalid$/.exec(bare)?.[1];
  if (guest) return guest;
  return bare.startsWith('mcp146-org-') && bare.endsWith(`@${INVITE_DOMAIN}`) ? 'organiser(.invalid)' : 'other';
}
const mailRoles = addresses => [...new Set(addresses.map(mailRole))].sort().join('+') || 'other';

/** The value of a property line, which can hold colons, as can a quoted parameter. */
const wholeValue = line => /^[\w.-]+(?:;[\w-]+=(?:"[^"]*"|[^";:])*)*:(.*)$/.exec(line ?? '')?.[1];
/** A value that is a plain protocol word or number; anything else is not printed. */
const tokenOf = line => (line === undefined ? 'none' : /^[\w-]+$/.exec(wholeValue(line) ?? '')?.[0] ?? '<not printed>');
const titleOf = block => (wholeValue(prop(block, 'SUMMARY')) ?? '').replace(/\\([\\;,nN])/g, (_, c) => (/n/i.test(c) ? '\n' : c));
const isOccurrence = block => prop(block, 'RECURRENCE-ID') !== undefined;
const shownTitle = (title, prefix) => (title.startsWith(prefix) ? redact(title.replace(/\p{C}/gu, '?')) : '<not printed>');

function describeMailBlock(block, prefix) {
  const dates = name => linesNamed(block.lines, name).map(line => shownLine(line)).join(' ');
  const answers = linesNamed(block.lines, 'ATTENDEE').map(line =>
    `${mailRole(wholeValue(line) ?? '')} ${/;PARTSTAT=([\w-]+)/i.exec(line)?.[1] ?? 'no PARTSTAT'}`);
  const kind = isOccurrence(block) ? 'one occurrence' : prop(block, 'RRULE') ? 'whole series (RRULE)' : 'an event with no RRULE';
  return `[${[kind, `SUMMARY ${shownTitle(titleOf(block), prefix)}`, `SEQUENCE ${tokenOf(prop(block, 'SEQUENCE'))}`,
    dates('RECURRENCE-ID'), `STATUS ${tokenOf(prop(block, 'STATUS'))}`, dates('EXDATE') || 'no EXDATE',
    `guests: ${answers.join(', ') || 'none'}`].filter(Boolean).join(', ')}]`;
}

/** Every part of a message, with its type in lower case. */
const mailParts = part => (part ? [{ ...part, type: (part.type ?? '').toLowerCase() }, ...(part.subParts ?? []).flatMap(mailParts)] : []);
const isCalendarPart = ({ type }) => type === 'text/calendar' || type === 'application/ics';

/** One matched message; `event` is undefined when no calendar part has a title with the prefix. */
async function readMail({ read, download }, email, prefix) {
  const parts = mailParts(email.bodyStructure);
  const status = parts.find(({ type }) => type === 'message/delivery-status');
  const bounce = status !== undefined || parts.some(({ type }) => type === 'multipart/report');
  let calendars = parts.filter(isCalendarPart);
  let to = email.to ?? [];
  const original = parts.find(({ type }) => type === 'message/rfc822');
  if (bounce && original) {
    const parsed = (await read('Email/parse', { blobIds: [original.blobId], properties: ['to', 'bodyStructure'] })).parsed?.[original.blobId];
    to = parsed?.to ?? [];
    if (!calendars.length) calendars = mailParts(parsed?.bodyStructure).filter(isCalendarPart);
  }

  let event;
  for (const part of calendars) {
    const data = await download(part);
    const blocks = recordBlocks(data);
    if (!blocks.some(block => titleOf(block).startsWith(prefix))) continue;
    const cut = (unfold(data).match(/^BEGIN:VEVENT$/gm) ?? []).length !== blocks.length;
    event = { method: tokenOf(calendarLines(data).find(line => nameOf(line) === 'METHOD')), blocks, cut };
    break;
  }
  // An update's original can name every guest, so a bounce's own report says whose it was.
  let recipients = to.map(({ email: address }) => address ?? '');
  if (status) {
    const named = [...(await download(status)).matchAll(/^Final-Recipient:\s*rfc822;\s*<?([^\s>]+)>?/gim)].map(([, address]) => address);
    if (named.length) recipients = named;
  }
  return { at: Date.parse(email.receivedAt), bounce, readable: calendars.length > 0, to: mailRoles(recipients), event };
}

/** Under an invitation, bounced or delivered here, the guests as it gives them. */
function printInvited(way, method, to, blocks) {
  if (method !== 'REQUEST') return;
  for (const line of blocks.flatMap(({ lines }) => linesNamed(lines, 'ATTENDEE'))) console.log(`    ${way} | METHOD ${method}, to ${to}: ${shownPerson(line)}`);
}

async function runMail({ getSession, jmap, downloadBlob }) {
  const [since = '', prefix = 'mcp-146 '] = process.argv.slice(3);
  const sinceMs = /T.*(Z|[+-]\d\d:\d\d)$/i.test(since) ? Date.parse(since) : NaN;
  if (Number.isNaN(sinceMs) || !/^mcp-146/i.test(prefix)) {
    check('mail: given a start time ending in Z or an offset, and a prefix that starts with "mcp-146"', false, 'nothing was requested');
    console.error(`      ${SCRIPT} mail 2026-12-25T22:15:00+11:00 "mcp-146 "`);
    return;
  }
  const zone = process.env.FASTMAIL_TIMEZONE || Intl.DateTimeFormat().resolvedOptions().timeZone;
  const seconds = ms => new Date(ms).toISOString().replace(/\.\d+Z$/, 'Z');
  const span = `${seconds(sinceMs)} to ${seconds(Date.now())}`;
  console.log(`Mail received ${span}; local times are in ${zone}`);

  const session = await getSession();
  const read = async (method, args) => {
    if (!MAIL_READS.includes(method)) throw new MailReadError(`refusing ${method}: this phase only reads`);
    const [name, result] = (await jmap(session, [[method, { accountId: session.accountId, ...args }, 'r']])).methodResponses[0];
    if (name !== method) throw new MailReadError(`${method} answered the error ${/^\w+$/.exec(result?.type ?? '')?.[0] ?? '(unnamed)'}`);
    return result;
  };
  const download = async part => (await downloadBlob(session, part.blobId, 'part', part.type)).toString('utf8');

  const ids = new Set();
  for (const words of [prefix.trim(), GUEST_DOMAIN, INVITE_DOMAIN]) {
    // Stopped by a page with nothing new to this search: a server that ignored `position` would
    // repeat one for ever.
    const matched = new Set();
    for (let position = 0; ;) {
      const page = (await read('Email/query', {
        filter: { text: words, after: seconds(sinceMs) }, sort: [{ property: 'receivedAt', isAscending: true }], position, limit: 100,
      })).ids;
      if (page.every(id => matched.has(id))) break;
      page.forEach(id => matched.add(id));
      position += page.length;
    }
    matched.forEach(id => ids.add(id));
  }
  const lag = 'A bounce can lag: run this again later before reading a missing message as none sent.';
  if (!ids.size) {
    console.log(`Nothing matches in that window, ${span}. Every folder was searched, with no mailbox filter; whether a`);
    console.log(`text search finds a bare domain inside an address is not measured. ${lag}`);
    return;
  }

  const messages = [];
  const errors = [];
  const all = [...ids];
  for (let i = 0; i < all.length; i += 50) {
    const { list } = await read('Email/get', { ids: all.slice(i, i + 50), properties: ['id', 'receivedAt', 'to', 'bodyStructure'] });
    for (const email of list) {
      try {
        messages.push(await readMail({ read, download }, email, prefix));
      } catch (err) {
        errors.push(mailErrorText(err));
      }
    }
  }
  check('every matched message could be read', errors.length === 0, errors.length ? `${errors.length} could not: ${[...new Set(errors)].join('; ')}` : `${messages.length}`);

  const found = messages.filter(({ event }) => event).sort((a, b) => a.at - b.at);
  console.log('');
  const byTitle = new Map();
  const undescribed = [];
  for (const { at, bounce, to, event: { method, blocks, cut } } of found) {
    const way = bounce ? 'bounce' : 'direct';
    try {
      const occurrences = blocks.filter(isOccurrence).length;
      const holds = `${blocks.some(block => !isOccurrence(block) && prop(block, 'RRULE')) ? 'the whole series' : 'no whole series'}, ` +
        `${occurrences} single-occurrence block(s)${cut ? ', and the calendar part is cut off' : ''}`;
      console.log(`${seconds(at)} (${clockIn(at, zone)} local) | ${way} | to ${to} | METHOD ${method} | ${holds} | ` +
        blocks.map(block => describeMailBlock(block, prefix)).join(' '));
      printInvited(way, method, to, blocks);
    } catch (err) {
      undescribed.push(mailErrorText(err));
      continue;
    }
    for (const title of new Set(blocks.map(titleOf).filter(t => t.startsWith(prefix)))) {
      byTitle.set(title, [...(byTitle.get(title) ?? []), { at, way, method, to }]);
    }
  }
  check('every message with such a title could be described', undescribed.length === 0,
    undescribed.length ? `${undescribed.length} could not, and are left out of the summary: ${[...new Set(undescribed)].join('; ')}` : `${found.length}`);
  const others = messages.filter(({ event }) => !event);
  console.log(`${others.length} other matches not printed (${others.filter(({ bounce, readable }) => bounce && !readable).length} of them bounces with no calendar part to read)`);
  // One with a calendar part cut off, or a reply with no title, would otherwise pass for unrelated mail.
  const invented = others.filter(({ bounce, to }) => bounce && to !== 'other').map(({ to }) => to);
  console.log(`Of those, bounces from an invented address or a given guest: ${[...new Set(invented)].sort().map(to => `${to} ${invented.filter(t => t === to).length}`).join(', ') || 'none'}`);

  console.log('\nPer title (a message holding two titles is under both):');
  for (const [title, sent] of byTitle) {
    const methods = [...new Set(sent.map(({ method }) => method))].map(method => `${sent.filter(s => s.method === method).length} ${method}`);
    const count = kind => sent.filter(({ way }) => way === kind).length;
    console.log(`  ${shownTitle(title, prefix)}: ${count('bounce')} bounce(s), ${count('direct')} direct; ${methods.join(', ')}: ` +
      sent.map(({ at, way, method, to }) => `${seconds(at)} ${way} ${method} to ${to}`).join('; '));
  }
  if (!byTitle.size) console.log('  none');
  console.log(lag);
}

// --- cleanup ------------------------------------------------------------------------------

/** The URL of everything in a collection, whatever it holds. */
async function membersOf(collectionUrl) {
  const xml = await davRead('PROPFIND', collectionUrl, PROPFIND(['d:getetag']), '1');
  const bare = href => pathOf(href).replace(/\/+$/, '');
  const hrefs = elAll(xml, 'response').map(block => unescapeXml(el(block, 'href') ?? '').trim());
  // The collection answers for itself, so a list without it was not read as this probe expects.
  if (!hrefs.some(href => href && bare(href) === bare(collectionUrl))) throw new Error('the listing of the collection could not be read');
  return hrefs.filter(href => bare(href) !== bare(collectionUrl)).map(abs);
}

/** Delete every event of a collection with scheduling off; true once it reads as empty. */
async function emptyCollection(collectionUrl) {
  try {
    const members = await membersOf(collectionUrl);
    let refused = 0;
    for (const url of members) {
      const res = await writeRaw('DELETE', url);
      if (!(succeeded(res) || res.status === 404)) refused++;
    }
    check('every event was deleted on its own, scheduling off', refused === 0, `${members.length - refused} of ${members.length}`);
    const left = (await membersOf(collectionUrl)).length;
    check('the collection is empty before its own delete', left === 0, `${left} left`);
    return left === 0;
  } catch (err) {
    check('the collection could be emptied', false, publishable(err?.message ?? String(err)));
    return false;
  }
}

async function runCleanup() {
  const homeUrl = await discoverHome();
  const { minted, foreign } = await collectionsNamed(homeUrl);
  if (foreign.length) console.error(`Left alone: ${foreign.length} calendar(s) of that name whose path this probe did not mint.`);
  if (!minted.length) {
    check(`a collection named ${JSON.stringify(CAL_NAME)} that this probe minted exists`, false,
      foreign.length ? 'the one of that name is not this probe\'s: refusing to delete it' : 'none carries that name');
    console.error('Nothing was deleted.');
    return;
  }

  for (const [i, url] of minted.entries()) {
    console.log(`\nMinted collection ${i + 1} of ${minted.length}`);
    // Listing the titles is a courtesy; what is deleted comes from emptyCollection's own listing.
    try {
      for (const r of await fetchResources(url)) console.log(`  - ${redact(summaryOf(r.data))}`);
    } catch (err) {
      check('its events could be listed', false, redact(err?.message ?? String(err)));
    }
    if (!await emptyCollection(url)) {
      console.error('  The collection is left in place: deleting it with an invitation inside would mail a decline.');
      continue;
    }
    const del = await writeRaw('DELETE', url.replace(/\/*$/, '/'));
    check('DELETE of the collection succeeded', succeeded(del), outcomeOf(del));
  }

  const left = (await collectionsNamed(homeUrl)).minted;
  check('every minted collection under that name is gone from the calendar home', left.length === 0,
    left.length ? `${left.length} remain(s)` : '');
}

try {
  // Imported here alone: jmaplib ends the process when there is no API token.
  if (MODE === 'mail') await runMail(await import('./jmaplib.mjs'));
  else await ({ create: runCreate, cleanup: runCleanup, reset: runReset, read: runRead }[MODE] ?? runWrites)();
} catch (err) {
  const message = MODE === 'mail' ? mailErrorText(err) : err?.message ?? String(err);
  // The write phases print no id or href, and a failed read's message holds one.
  check(`${MODE} completed without throwing`, false, ['create', 'cleanup'].includes(MODE) ? redact(message) : publishable(message));
}

if (failures() > 0) {
  console.error(`\n${failures()} check(s) FAILED.`);
  if (minting) {
    console.error('Nothing was auto-deleted. Whatever was minted or written is removed by:');
    printCleanupCommand(console.error);
  }
  process.exitCode = 1;
}
