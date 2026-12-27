// What this probe settles
// -----------------------
// Whether Node's built-in `fetch` keeps its connection to Fastmail's CalDAV server open between
// calendar searches, and what it costs when it does not (#317). A search is a REPORT, and undici
// closes the connection after a request that has a body unless the method is on its own short
// list, which has PROPFIND on it and not REPORT. So the two are sent in turn to one calendar:
// PROPFIND is the control that shows the server allows the connection to be kept.
//
// REPORTs are then sent to a local server, which takes Fastmail out of the question, by `fetch`
// and by a `node:http` keep-alive agent.
//
// It measures the `fetch` of the Node version that runs it, not this server's tools.
//
// READ-ONLY (PROPFIND and REPORT). Output is counts, timings and PASS/FAIL, safe to quote.
//
// Run: python scripts/probes/run-probe.py calendar-connection-reuse.probe.mjs

import dc from 'node:diagnostics_channel';
import http from 'node:http';
import { DAVClient } from 'tsdav';
import { makeChecker } from './probelib.mjs';

const USERNAME = process.env.FASTMAIL_CALDAV_USERNAME;
const PASSWORD = process.env.FASTMAIL_CALDAV_PASSWORD;

if (!USERNAME || !PASSWORD) {
  console.error('FAIL  FASTMAIL_CALDAV_USERNAME / FASTMAIL_CALDAV_PASSWORD not set.');
  console.error('      Run through: python scripts/probes/run-probe.py calendar-connection-reuse.probe.mjs');
  process.exit(1);
}

const REQUESTS = 5;
// Longer than undici keeps an idle connection (4 s by default), so none is left from before.
const IDLE_MS = 6000;
const PROPFIND_BODY = '<d:propfind xmlns:d="DAV:"><d:prop><d:resourcetype/></d:prop></d:propfind>';
// A UID no event has, so the answer is empty and the time is not the size of a calendar.
const REPORT_BODY = '<c:calendar-query xmlns:c="urn:ietf:params:xml:ns:caldav" xmlns:d="DAV:"><d:prop><d:getetag/></d:prop>'
  + '<c:filter><c:comp-filter name="VCALENDAR"><c:comp-filter name="VEVENT"><c:prop-filter name="UID">'
  + '<c:text-match match-type="equals">no-such-uid-317</c:text-match>'
  + '</c:prop-filter></c:comp-filter></c:comp-filter></c:filter></c:calendar-query>';

const { check, failures } = makeChecker();
const pause = ms => new Promise(resolve => setTimeout(resolve, ms));
const median = list => [...list].sort((a, b) => a - b)[Math.floor(list.length / 2)];

let opened = 0;
dc.subscribe('net.client.socket', () => { opened++; });

/** One warm-up request, then REQUESTS in turn: how many connections those opened, and their times. */
async function inTurn(send) {
  await send();
  const before = opened;
  const times = [];
  for (let i = 0; i < REQUESTS; i++) {
    const start = performance.now();
    await send();
    times.push(performance.now() - start);
  }
  return { connections: opened - before, ms: Math.round(median(times)) };
}

const show = (label, { connections, ms }) =>
  console.log(`${label}: ${connections} new connection(s) for ${REQUESTS} requests, median ${ms} ms`);

async function fastmail() {
  const client = new DAVClient({
    serverUrl: 'https://caldav.fastmail.com',
    credentials: { username: USERNAME, password: PASSWORD },
    authMethod: 'Basic',
    defaultAccountType: 'caldav',
    fetchOptions: { redirect: 'error' },
  });
  await client.login();
  // Every check on reuse passes on a low count, so a counter that counts nothing must fail.
  check('the counter saw the login connect', opened > 0);
  const [calendar] = await client.fetchCalendars();
  const authorization = `Basic ${Buffer.from(`${USERNAME}:${PASSWORD}`).toString('base64')}`;
  const statuses = new Set();
  const sender = (method, depth, body) => async () => {
    const response = await fetch(calendar.url, {
      method, body, redirect: 'error', headers: { authorization, depth, 'content-type': 'text/xml; charset=utf-8' },
    });
    await response.text();
    statuses.add(response.status);
  };
  await pause(IDLE_MS);
  const propfind = await inTurn(sender('PROPFIND', '0', PROPFIND_BODY));
  await pause(IDLE_MS);
  const report = await inTurn(sender('REPORT', '1', REPORT_BODY));
  show('Fastmail, fetch, PROPFIND', propfind);
  show('Fastmail, fetch, REPORT', report);
  check('every Fastmail request was answered 207', statuses.size === 1 && statuses.has(207), `statuses ${[...statuses].join(', ')}`);
  // One is allowed: undici can open a second connection before the first is back in its pool.
  check('control: PROPFIND kept its connection', propfind.connections <= 1);
  check('REPORT kept its connection', report.connections <= 1);
}

async function local() {
  const server = http.createServer((req, res) => { req.resume(); req.on('end', () => res.end('ok')); });
  await new Promise(resolve => server.listen(0, '127.0.0.1', resolve));
  const url = `http://127.0.0.1:${server.address().port}/`;
  const agent = new http.Agent({ keepAlive: true });
  // The pause lets the connection go back to its pool before the next request.
  const viaFetch = async () => {
    await (await fetch(url, { method: 'REPORT', body: REPORT_BODY })).text();
    await pause(20);
  };
  const viaAgent = async () => {
    await new Promise((resolve, reject) => {
      const request = http.request(url, { method: 'REPORT', agent }, response => { response.resume(); response.on('end', resolve); });
      request.on('error', reject);
      request.end(REPORT_BODY);
    });
    await pause(20);
  };
  try {
    const byFetch = await inTurn(viaFetch);
    const byAgent = await inTurn(viaAgent);
    console.log(`Local server, REPORT: fetch opened ${byFetch.connections} new connection(s) for ${REQUESTS} requests, a node:http keep-alive agent ${byAgent.connections}`);
    check('control: a keep-alive agent kept its connection for REPORT', byAgent.connections === 0);
  } finally {
    agent.destroy();
    server.closeAllConnections();
    server.close();
  }
}

console.log(`Node ${process.version}, undici ${process.versions.undici}`);
try {
  await fastmail();
  await local();
} catch (err) {
  // The name alone: a library's message can carry the request url, which holds the account name.
  check('the probe ran to the end', false, err instanceof Error ? err.name : 'a non-Error was thrown');
}
process.exitCode = failures() ? 1 : 0;
