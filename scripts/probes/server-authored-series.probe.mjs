// What this probe settles
// -----------------------
// Whether a repeating event THIS server's create_calendar_event writes (#146) is stored by
// Fastmail as sent, expanded by Fastmail's server to the occurrences asked for, and shown by the
// Fastmail web app as its own series would be. The first two are checked here; the third is a
// person looking at a screen, so the probe is two phases with that person in between, as
// `server-authored-events.probe.mjs` is for single events.
//
// Usage (via the token launcher; `npm run build` first):
//
//   python scripts/probes/run-probe.py server-authored-series.probe.mjs create  [calendarName]
//   ... the operator opens the Fastmail web app and looks at the nine series ...
//   python scripts/probes/run-probe.py server-authored-series.probe.mjs cleanup [calendarName]
//
// `calendarName` defaults to "MCP series probe calendar" and must be the SAME in both phases.
//
// WHY THE FIXTURES PERSIST. A person has to view them, so `create` leaves them in place and only
// `cleanup` removes them. Three never end, so an un-run `cleanup` leaves a calendar that repeats
// for good. Only the reminders series can alert anyone, by pop-up: the other eight are made with an
// empty reminder list, since one left out makes an event follow the calendar's default reminders.
//
// NEVER TOUCH A COLLECTION IT DID NOT MINT. `cleanup` deletes whole collections, and a display
// name cannot identify one: a target must carry the name AND a last path segment starting with
// `mcp-146-`, which only `create` mints. `create` mints a fresh collection on every run, with no
// fallback, and addresses its writes by that URL. Anything else is refused, non-zero.
//
// NO PARTICIPANTS: an attendee makes the server send real mail (see the README).
//
// WHAT IS PRINTED, per series: the tool's response verbatim, the stored resource raw (REPORT, no
// expand), the starts the server expanded it to, the checks, and what to look for in the web app.
// Output redacts the account name and every email-shaped string.

import { makeChecker, mintedPath, text, jsonOf } from './probelib.mjs';
import { createClient } from '../mcp-harness.mjs';

const SCRIPT = 'python scripts/probes/run-probe.py server-authored-series.probe.mjs';
const USERNAME = process.env.FASTMAIL_CALDAV_USERNAME;
const PASSWORD = process.env.FASTMAIL_CALDAV_PASSWORD;

if (!USERNAME || !PASSWORD) {
  console.error('FAIL  FASTMAIL_CALDAV_USERNAME / FASTMAIL_CALDAV_PASSWORD not set.');
  console.error(`      Run through: ${SCRIPT} <create|cleanup>`);
  process.exit(1);
}

const MODE = process.argv[2];
if (MODE !== 'create' && MODE !== 'cleanup') {
  console.error('FAIL  first argument must be "create" or "cleanup".');
  console.error(`      ${SCRIPT} create  [calendarName]`);
  console.error(`      ${SCRIPT} cleanup [calendarName]`);
  process.exit(1);
}
const CAL_NAME = process.argv[3] || 'MCP series probe calendar';
const CLEANUP_COMMAND = `${SCRIPT} cleanup ${JSON.stringify(CAL_NAME)}`;

const MINTED_PREFIX = 'mcp-146-';
const { mintedSegment, isMinted } = mintedPath(MINTED_PREFIX);

const ROOT = 'https://caldav.fastmail.com/dav/';
const AUTH = 'Basic ' + Buffer.from(`${USERNAME}:${PASSWORD}`).toString('base64');

// An href can carry the address percent-encoded.
const redact = s => String(s)
  .split(USERNAME).join('<account>')
  .split(encodeURIComponent(USERNAME)).join('<account>')
  .replace(/[A-Z0-9._%+-]+(?:@|%40)[A-Z0-9.-]+\.[A-Z]{2,}/gi, '<email>');

const { check, failures } = makeChecker();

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
  return { status: res.status, statusText: res.statusText, text: await res.text() };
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
 *  src/caldav-client.ts sends through its CalDAV library. */
function calendarQuery(window) {
  const range = window && `start="${utcStamp(window.startMs)}" end="${utcStamp(window.endMs)}"`;
  return `<?xml version="1.0" encoding="utf-8"?>\n` +
    `<c:calendar-query xmlns:c="urn:ietf:params:xml:ns:caldav" xmlns:d="DAV:"><d:prop><d:getetag/>` +
    (range ? `<c:calendar-data><c:expand ${range}/></c:calendar-data>` : '<c:calendar-data/>') +
    `</d:prop><c:filter><c:comp-filter name="VCALENDAR"><c:comp-filter name="VEVENT">` +
    (range ? `<c:time-range ${range}/>` : '') +
    `</c:comp-filter></c:comp-filter></c:filter></c:calendar-query>`;
}

async function discoverHome() {
  const root = await davRead('PROPFIND', ROOT, PROPFIND(['d:current-user-principal']), '0');
  const principal = el(el(root, 'current-user-principal') ?? '', 'href');
  if (!principal) throw new Error('could not read current-user-principal');
  const prin = await davRead('PROPFIND', abs(principal.trim()), PROPFIND(['c:calendar-home-set']), '0');
  const home = el(el(prin, 'calendar-home-set') ?? '', 'href');
  if (!home) throw new Error('could not read calendar-home-set');
  return abs(home.trim());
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
    console.log(`Calendar home: ${redact(homeUrl)}`);
    console.log(`Temporary calendar display name: ${JSON.stringify(CAL_NAME)}`);

    const { minted, foreign } = await collectionsNamed(homeUrl);
    if (foreign.length) {
      check('no collection outside this probe carries the display name', false,
        `a calendar named ${JSON.stringify(CAL_NAME)} exists and is not this probe's`);
      console.error(`\nStopping: ${redact(foreign[0])} carries that display name, but its path does not`);
      console.error(`start with "${MINTED_PREFIX}", so it is a real calendar. Nothing was written. Choose another name:`);
      console.error(`  ${SCRIPT} create "MCP series probe calendar 2"`);
      return;
    }
    if (minted.length) {
      console.log(`\n${minted.length} earlier minted collection(s) under this name exist; this run leaves them alone,`);
      console.log('and `cleanup` will delete them all.');
    }

    const calendarUrl = new URL(`${mintedSegment()}/`, homeUrl).href;
    minting = true;
    const mk = await dav('MKCALENDAR', calendarUrl, {
      body: `<?xml version="1.0" encoding="utf-8"?>\n` +
        `<c:mkcalendar xmlns:d="DAV:" xmlns:c="urn:ietf:params:xml:ns:caldav"><d:set><d:prop>` +
        `<d:displayname>${escapeXml(CAL_NAME)}</d:displayname>` +
        `<c:supported-calendar-component-set><c:comp name="VEVENT"/></c:supported-calendar-component-set>` +
        `</d:prop></d:set></c:mkcalendar>`,
    });
    check('MKCALENDAR created the temporary collection', succeeded(mk), outcomeOf(mk));
    if (!succeeded(mk)) {
      // Terminal: any existing calendar used instead would be one `cleanup` must not delete.
      console.error('\nStopping: this probe never writes into a calendar it did not mint. No event was written.');
      return;
    }
    console.log(`  ${redact(calendarUrl)}`);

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
    console.log('\nThe series are LEFT IN PLACE for viewing. When you are done, this deletes EVERY collection');
    console.log('this probe has minted under this name:');
    console.log(`  ${CLEANUP_COMMAND}`);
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
    console.log(`\nStored resource: ${redact(resource.href)}`);
    console.log(indent(redact(resource.data)));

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

// --- cleanup ------------------------------------------------------------------------------

async function runCleanup() {
  const homeUrl = await discoverHome();
  console.log(`Calendar home: ${redact(homeUrl)}`);
  const { minted, foreign } = await collectionsNamed(homeUrl);
  for (const url of foreign) {
    console.error(`Not this probe's, left alone: ${redact(url)} (its path does not start with "${MINTED_PREFIX}")`);
  }
  if (!minted.length) {
    check(`a collection named ${JSON.stringify(CAL_NAME)} that this probe minted exists`, false,
      foreign.length ? 'the one of that name is not this probe\'s: refusing to delete it' : 'none carries that name');
    console.error('Nothing was deleted.');
    return;
  }

  for (const url of minted) {
    console.log(`\n${redact(url)}`);
    // Listing what goes is a courtesy: a failed read must not strand the collection.
    try {
      for (const r of await fetchResources(url)) console.log(`  - ${redact(summaryOf(r.data))}`);
    } catch (err) {
      check('its events could be listed', false, redact(err?.message ?? String(err)));
    }
    const del = await dav('DELETE', url);
    check('DELETE of the collection succeeded', succeeded(del), outcomeOf(del));
  }

  const left = (await collectionsNamed(homeUrl)).minted;
  check('every minted collection under that name is gone from the calendar home', left.length === 0,
    left.length ? `${left.length} remain(s)` : '');
}

try {
  await (MODE === 'create' ? runCreate() : runCleanup());
} catch (err) {
  check(`${MODE} completed without throwing`, false, redact(err?.message ?? String(err)));
}

if (failures() > 0) {
  console.error(`\n${failures()} check(s) FAILED.`);
  if (minting) {
    console.error('Nothing was auto-deleted. Whatever was minted or written is removed by:');
    console.error(`  ${CLEANUP_COMMAND}`);
  }
  process.exitCode = 1;
}
