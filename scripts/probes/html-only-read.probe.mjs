// How much smaller is an HTML-only message once get_email converts it to text (#250), and
// how much of that text is link addresses?
//
// get_email reads a non-draft message with no non-blank text/plain value as its HTML run
// through htmlToText (links kept as "text [address]"). This probe measures what that costs
// on real mail: HTML bytes against converted-text bytes, the largest converted text, and
// how much of the text is link addresses written in brackets, including the bytes spent
// repeating an address the message already carried. Those are the numbers behind keeping
// every address rather than writing each link once.
//
// Selection follows the server's own test: not a draft, no non-blank text/plain value
// (isBlank), and an HTML value. HTML values are fetched explicitly, so a
// multipart/alternative whose text/plain part is empty is seen too, and counted on its own.
//
// Uses the BUILT conversion (dist/body-format.js), so run `npm run build` first. Raw JMAP,
// not the built server. READ-ONLY: Email/query and Email/get. Output is counts and byte
// sizes only - no id, subject, address, link or body text - so a run can be quoted into a
// public issue or commit.
//
// Usage: node scripts/probes/html-only-read.probe.mjs [messagesToScan=300]

import { getSession, AUTH } from './jmaplib.mjs';
import { htmlToText, isBlank } from '../../dist/body-format.js';

const SCAN = Math.max(1, Number.parseInt(process.argv[2] ?? '300', 10) || 300);
const PAGE = 50;
const bytes = (s) => Buffer.byteLength(s, 'utf8');

// Not jmaplib's jmap(): that throws with the response body in the message. A failure here
// reports the HTTP status or the JMAP error type only, never a body.
async function call(s, methodCall, name) {
  const res = await fetch(s.apiUrl, {
    method: 'POST',
    headers: { ...AUTH, 'Content-Type': 'application/json' },
    body: JSON.stringify({ using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'], methodCalls: [methodCall] }),
  });
  if (res.status === 401) { console.error('AUTH FAILED: 401 from the JMAP API. Stopping.'); process.exit(3); }
  let body = null;
  try { body = await res.json(); } catch { /* reported as a status below */ }
  if (!res.ok || !body) { console.error(`${name} failed: HTTP ${res.status}`); process.exit(1); }
  const entry = body.methodResponses?.[0];
  if (!entry || entry[0] === 'error') { console.error(`${name} failed: ${entry?.[1]?.type ?? 'no response'}`); process.exit(1); }
  return entry[1];
}

// Mirrors extractBody in src/email-formatter.ts: a typeless part counts as the wanted type.
function bodyOf(parts, values, type) {
  const chunks = [];
  for (const p of parts ?? []) {
    if (p.type && p.type !== type) continue;
    const v = values?.[p.partId]?.value;
    if (v) chunks.push(v);
  }
  return chunks.length ? chunks.join('\n') : null;
}

const s = await getSession();
const query = await call(s, ['Email/query', {
  accountId: s.accountId,
  sort: [{ property: 'receivedAt', isAscending: false }],
  limit: SCAN,
}, 'q'], 'Email/query');
const ids = query.ids ?? [];

const totals = {
  scanned: 0, htmlOnly: 0, emptyPlainAlternative: 0, blankConversion: 0,
  htmlBytes: 0, htmlPartBytes: 0, textBytes: 0, maxTextBytes: 0,
  addressCount: 0, distinctAddresses: 0, addressBytes: 0, repeatBytes: 0,
};

for (let at = 0; at < ids.length; at += PAGE) {
  const got = await call(s, ['Email/get', {
    accountId: s.accountId,
    ids: ids.slice(at, at + PAGE),
    properties: ['id', 'keywords', 'textBody', 'htmlBody', 'bodyValues'],
    bodyProperties: ['partId', 'type', 'size'],
    fetchTextBodyValues: true,
    fetchHTMLBodyValues: true,
  }, 'g'], 'Email/get');

  for (const e of got.list ?? []) {
    totals.scanned++;
    if (e.keywords?.$draft) continue;
    const plain = bodyOf(e.textBody, e.bodyValues, 'text/plain');
    if (!isBlank(plain)) continue;
    const html = bodyOf(e.htmlBody, e.bodyValues, 'text/html');
    if (!html) continue;

    totals.htmlOnly++;
    if ((e.textBody ?? []).some((p) => p.type === 'text/plain')) totals.emptyPlainAlternative++;
    totals.htmlBytes += bytes(html);
    totals.htmlPartBytes += (e.htmlBody ?? [])
      .filter((p) => !p.type || p.type === 'text/html')
      .reduce((sum, p) => sum + (typeof p.size === 'number' ? p.size : 0), 0);

    const text = htmlToText(html);
    if (isBlank(text)) { totals.blankConversion++; continue; }
    const textBytes = bytes(text);
    totals.textBytes += textBytes;
    totals.maxTextBytes = Math.max(totals.maxTextBytes, textBytes);

    // htmlToText writes a link as "text [address]"; an address never holds a space or "]".
    const seen = new Set();
    for (const [whole, address] of text.matchAll(/\[([a-z][a-z0-9+.-]*:[^\]\s]+)\]/gi)) {
      totals.addressCount++;
      totals.addressBytes += bytes(whole);
      if (seen.has(address)) totals.repeatBytes += bytes(whole);
      else seen.add(address);
    }
    totals.distinctAddresses += seen.size;
  }
}

const pct = (part, whole) => (whole > 0 ? `${((100 * part) / whole).toFixed(1)}%` : 'n/a');
console.log(`messages scanned:                      ${totals.scanned}`);
console.log(`HTML-only (non-draft):                 ${totals.htmlOnly}`);
console.log(`  of which empty text/plain alternative: ${totals.emptyPlainAlternative}`);
console.log(`  of which convert to nothing:         ${totals.blankConversion}`);
console.log(`HTML bytes (values):                   ${totals.htmlBytes}`);
console.log(`HTML bytes (part sizes):               ${totals.htmlPartBytes}`);
console.log(`converted-text bytes:                  ${totals.textBytes} (${pct(totals.textBytes, totals.htmlBytes)} of the HTML)`);
console.log(`largest converted text, bytes:         ${totals.maxTextBytes}`);
console.log(`link addresses written:                ${totals.addressCount}`);
console.log(`distinct addresses (per message, summed): ${totals.distinctAddresses}`);
console.log(`address bytes:                         ${totals.addressBytes} (${pct(totals.addressBytes, totals.textBytes)} of the text)`);
console.log(`repeated-address bytes:                ${totals.repeatBytes} (${pct(totals.repeatBytes, totals.textBytes)} of the text)`);
