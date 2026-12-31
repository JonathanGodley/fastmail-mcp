// What this probe settles
// -----------------------
// Whether a real account's server names a record's address the same way in every answer of one
// lookup, so that the event and task tools' rule (#347: a record is used only at the address that
// was asked for) refuses nothing on an honest server. The rule compares addresses as the server
// wrote them, so a server that gave `@` in one answer and `%40` in the next would have its own
// records refused.
//
// Through the BUILT server (dist/index.js):
//   - `list_tasks` reads every listed task list without an error; a record at an address that was
//     not asked for fails that whole call. No tool gets one task, so tasks are measured by that alone
//   - `get_calendar_event` returns events of the window by id, and by url as the listing gave it,
//     with no `misdirected` entry. By id, the tool takes only an answer at the address its query
//     named, as written, so a pass there says those two agreed
//   - it returns them again by the url with `%40` written as `@`, and with `@` written as `%40`
//   - the url in each of those answers is compared, as written, with the listing's url for the
//     event: how many are the same, differ only in `@` against `%40`, or differ otherwise. Only the
//     last is a FAIL; the second is what is being measured, and the tool did not refuse it. Where an
//     id names several records, the one compared is the copy at the listed url
//
// The tool does not say outright that a url ADDRESSED the event. That is read from its answer: the
// event at that url came back, without the note that an id names several records, which the tool
// adds when several answered and none was addressed.
//
// READ-ONLY: it calls list and get tools alone, and creates, changes and deletes nothing.
//
// It prints counts, error classes and whether an error says "not asked for", never a value from the
// account, so nothing it prints needs redacting.
//
// WHAT IT DOES NOT COVER: the write tools, and an address with neither `@` nor `%40` in it. The
// account's own address can stand in every url, so the record's own name (the last part of its url)
// is counted apart. A case the account has no record for is printed as NOT EXERCISED, not as a pass,
// and calendars or task lists that the server failed to list are counted as NOT READ.
//
// Run: python scripts/probes/run-probe.py answered-address.probe.mjs [daysEachSide [maxEvents]]
//      (60 days and 40 events by default)
// Requires FASTMAIL_API_TOKEN plus FASTMAIL_CALDAV_USERNAME/PASSWORD; the launcher injects all
// three. Build first: npm run build.

import { createClient } from '../mcp-harness.mjs';
import { makeChecker, jsonOf, text } from './probelib.mjs';

const DAYS = Number(process.argv[2] ?? 60);
const MAX_EVENTS = Number(process.argv[3] ?? 40);
if (![DAYS, MAX_EVENTS].every(n => Number.isInteger(n) && n > 0)) {
  console.error('FAIL  daysEachSide and maxEvents must be whole numbers above zero.');
  process.exit(1);
}
if (!process.env.FASTMAIL_CALDAV_USERNAME || !process.env.FASTMAIL_CALDAV_PASSWORD) {
  console.error('FAIL  FASTMAIL_CALDAV_USERNAME / FASTMAIL_CALDAV_PASSWORD not set.');
  console.error('      Run through: python scripts/probes/run-probe.py answered-address.probe.mjs');
  process.exit(1);
}

const PAGE = 100;
const { check, failures } = makeChecker();
const client = createClient({ env: process.env });

/** What may be printed of an error: its class or code, and whether it is the refusal under test. */
function describeError(err) {
  const message = String(err?.message ?? err);
  const code = /^JSON-RPC error: \{"code":(-?\d+)/.exec(message)?.[1];
  const kind = code ? `MCP error ${code}` : (err?.constructor?.name ?? typeof err);
  return `${kind}, "not asked for" in its text: ${message.includes('not asked for') ? 'yes' : 'no'}`;
}

async function callText(tool, args) {
  const result = await client.call(tool, args);
  if (result?.isError) throw new Error(text(result));
  return text(result);
}

async function readRows(tool, args) {
  const rows = [];
  for (let position = 0; position !== undefined;) {
    const answer = await callText(tool, { ...args, limit: PAGE, position });
    rows.push(...jsonOf(answer));
    const next = /nextPosition: (\d+)/.exec(answer.split('\n', 1)[0])?.[1];
    position = next === undefined ? undefined : Number(next);
  }
  return rows;
}

/** One check kind: runs `attempt` on each item; it returns nothing for a pass, or what was wrong. */
async function checkEach(label, items, attempt, counts = '') {
  if (items.length === 0) {
    console.log(`NOT EXERCISED ${label}: nothing to try`);
    return;
  }
  const wrong = new Map();
  let passed = 0;
  for (const item of items) {
    let problem;
    try {
      problem = await attempt(item);
    } catch (err) {
      problem = describeError(err);
    }
    if (problem === undefined) passed++;
    else wrong.set(problem, (wrong.get(problem) ?? 0) + 1);
  }
  const problems = [...wrong].map(([problem, count]) => `; ${count} x ${problem}`).join('');
  check(label, passed === items.length, `tried ${items.length}, passed ${passed}${counts}${problems}`);
}

/** The rows of a call that lists calendars or task lists, with a line for those its note says failed to list. */
async function readCollections(tool) {
  const answer = await callText(tool, {});
  // A name in the JSON cannot hold a line break, so this is the tool's own note.
  const failed = /\n\nNote: (?:a|(\d+)) collections? /.exec(answer);
  if (failed) console.log(`NOT READ: ${failed[1] ?? 1} (${tool} says so many collections failed to list)`);
  return jsonOf(answer);
}

/** An empty list stands in for one that failed. */
async function checkList(label, read) {
  try {
    const rows = await read();
    check(label, true, `returned ${rows.length}`);
    return rows;
  } catch (err) {
    check(label, false, describeError(err));
    return [];
  }
}

const recordName = url => url.split('/').findLast(Boolean) ?? '';
const hasRaw = value => value.includes('@');
const hasEncoded = value => /%40/.test(value);
const hasSign = value => hasRaw(value) || hasEncoded(value);
const oneSpelling = url => url.replaceAll('%40', '@');
const count = (values, test) => values.filter(test).length;
const signCounts = values => `${count(values, hasRaw)} with "@", ${count(values, hasEncoded)} with "%40"`;

function compareUrl(returned, listed) {
  if (returned === listed) return 'same';
  return oneSpelling(returned) === oneSpelling(listed) ? 'respelled' : 'other';
}

async function getEvent(eventId, wanted, isUrl, returnedUrls) {
  const answer = await callText('get_calendar_event', { eventId });
  const event = jsonOf(answer);
  if (event.id !== wanted.id) return 'answered with another event';
  const copies = isUrl ? [] : (event.otherCopies ?? []);
  const returned = [event, ...copies].map(copy => copy.url ?? '');
  const url = returned.find(copy => compareUrl(copy, wanted.url) !== 'other') ?? returned[0];
  const comparison = compareUrl(url, wanted.url);
  returnedUrls.push({ url, comparison });
  if (event.unreadableCopies?.some(copy => copy.misdirected)) return 'answered with a misdirected entry';
  if (comparison === 'other') return 'answered with the event at another url';
  return isUrl && answer.includes('\n\nNote: this event id names') ? 'answered without taking the url as addressing it' : undefined;
}

/** `checkEach` over `get_calendar_event`, then how the urls it returned compare with the listed ones. */
async function checkGets(label, events, idOf, isUrl, counts) {
  const returnedUrls = [];
  await checkEach(label, events, event => getEvent(idOf(event), event, isUrl, returnedUrls), counts);
  if (events.length === 0) return;
  const tally = kind => count(returnedUrls, ({ comparison }) => comparison === kind);
  console.log(`COUNT ${label}: urls returned ${returnedUrls.length}; same as listed, as written ${tally('same')}; `
    + `differing only in "@" against "%40" ${tally('respelled')}; differing otherwise ${tally('other')}; `
    + `returned urls ${signCounts(returnedUrls.map(({ url }) => url))}`);
}

async function probeTasks() {
  const lists = await checkList('list_task_lists', () => readCollections('list_task_lists'));
  const urls = [];
  await checkEach('list_tasks, every listed task list', lists, async ({ url }) => {
    const rows = await readRows('list_tasks', { listId: url, status: 'all' });
    urls.push(...rows.map(row => row.url ?? ''));
  });
  console.log(`COUNT tasks read: ${urls.length}; listed urls ${signCounts(urls)}; record names ${signCounts(urls.map(recordName))}`);
  return urls;
}

async function probeEvents() {
  const day = offset => new Date(Date.now() + offset * 86400000).toISOString().slice(0, 10);
  await checkList('list_calendars', () => readCollections('list_calendars'));
  const rows = await checkList(`list_calendar_events, ${DAYS} days each side`, () =>
    readRows('list_calendar_events', { startDate: day(-DAYS), endDate: day(DAYS) }));

  // A repeating event has a row per occurrence, all with one url.
  const events = [...new Map(rows.filter(row => row.id && row.url).map(row => [row.url, row])).values()];
  const signFirst = event => (hasSign(event.id) || hasSign(recordName(event.url)) ? 0 : 1);
  const tried = events.toSorted((a, b) => signFirst(a) - signFirst(b)).slice(0, MAX_EVENTS);
  const ids = tried.map(event => event.id);
  const urls = tried.map(event => event.url);
  console.log(`COUNT events found: ${events.length}, tried: ${tried.length}; rows with no id or url: ${count(rows, row => !row.id || !row.url)}`);

  await checkGets('get_calendar_event by id', tried, event => event.id, false, `; ids ${signCounts(ids)}`);
  await checkGets('get_calendar_event by url as listed', tried, event => event.url, true,
    `; listed urls ${signCounts(urls)}; record names ${signCounts(urls.map(recordName))}`);
  await checkGets('get_calendar_event by url, "%40" written as "@"', tried.filter(event => hasEncoded(event.url)),
    event => event.url.replaceAll('%40', '@'), true);
  await checkGets('get_calendar_event by url, "@" written as "%40"', tried.filter(event => hasRaw(event.url)),
    event => event.url.replaceAll('@', '%40'), true);
  return urls;
}

try {
  await client.init();
  const addresses = [...await probeTasks(), ...await probeEvents()];
  if (!addresses.some(hasSign)) console.log('NOT EXERCISED no event or task tried has "@" or "%40" in its address');
  else if (!addresses.some(url => hasSign(recordName(url)))) console.log('NOT EXERCISED no event or task tried has "@" or "%40" in its own name, only in the path above it');
} catch (err) {
  check('the run finished', false, describeError(err));
} finally {
  client.close();
}

process.exitCode = failures() === 0 ? 0 : 1;
