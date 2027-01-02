// Does Fastmail accept the raw header form `header:List-Unsubscribe` beside
// `header:List-Unsubscribe:asURLs` in one Email/get, and return it under that key (#293)?
// The reads that return `listUnsubscribe` now ask for both, so a refusal would break them all.
//
// Checked for the list reads' property set and for the full-message one: neither header form
// may displace the other, so every message whose raw value has a bracketed entry must carry a
// non-empty asURLs array too.
//
// It also counts the raw values that hold an encoded word, and how many of those the built
// `listUnsubscribeUrls` reads differently from the server's asURLs value. When none holds
// one, the run has not shown that Fastmail returns encoded words undecoded, and says so.
//
// Raw JMAP with the BUILT property lists, so run `npm run build` first. READ-ONLY:
// Email/query (limit 10) and Email/get. Prints booleans, counts and error types only, never
// a header value, URL, address, subject or id.

import { getSession, AUTH } from './jmaplib.mjs';
import { makeChecker } from './probelib.mjs';
import { EMAIL_PROPERTIES_COMPACT, EMAIL_PROPERTIES_VERBOSE } from '../../dist/jmap-email-properties.js';
import { listUnsubscribeUrls } from '../../dist/email-formatter.js';

const RAW = 'header:List-Unsubscribe';
const AS_URLS = 'header:List-Unsubscribe:asURLs';

const { check, failures } = makeChecker();
const finish = () => {
  console.log(failures() ? `LIST-UNSUBSCRIBE-RAW: ${failures()} FAILED` : 'LIST-UNSUBSCRIBE-RAW: ALL PASS');
  process.exit(failures() ? 1 : 0);
};
const s = await getSession();

// One method call; the result's arguments, or the error type. Not jmaplib's jmap(), which
// puts the response body in the message it throws.
async function call(method, args) {
  const res = await fetch(s.apiUrl, {
    method: 'POST',
    headers: { ...AUTH, 'Content-Type': 'application/json' },
    body: JSON.stringify({
      using: ['urn:ietf:params:jmap:core', 'urn:ietf:params:jmap:mail'],
      methodCalls: [[method, { accountId: s.accountId, ...args }, 'c']],
    }),
  });
  let body = null;
  try { body = await res.json(); } catch { /* reported as a status below */ }
  const [name, result] = body?.methodResponses?.[0] ?? [];
  if (res.ok && name === method) return { ok: true, result };
  return { ok: false, type: `HTTP ${res.status} ${result?.type ?? body?.type ?? 'no error type'}` };
}

const query = await call('Email/query', { filter: { header: ['List-Unsubscribe'] }, limit: 10 });
check('Email/query filtered on the header: accepted', query.ok, query.type);
if (!query.ok) finish();
const { ids } = query.result;
check('at least one message carries the header', ids.length > 0);
if (ids.length === 0) finish();

const isText = value => typeof value === 'string' && value !== '';
const ENCODED_WORD = /=\?[^?\s]+\?[QB]\?[^?\s]*\?=/i;

for (const [set, properties] of Object.entries({ compact: EMAIL_PROPERTIES_COMPACT, verbose: EMAIL_PROPERTIES_VERBOSE })) {
  check(`${set}: the built property list asks for both forms`, [RAW, AS_URLS].every(p => properties.includes(p)));
  const get = await call('Email/get', { ids, properties: [...properties] });
  check(`${set}: Email/get with both header forms: accepted`, get.ok, get.type);
  if (!get.ok) continue;
  const { list } = get.result;
  check(`${set}: Email/get returned every message`, list.length === ids.length, `${list.length} of ${ids.length}`);

  const present = list.filter(email => isText(email[RAW])).length;
  check(`${set}: every message has a non-empty string under ${RAW}`, present === list.length, `${present} of ${list.length}`);
  const bracketed = list.filter(email => isText(email[RAW]) && /<[^<>]+>/.test(email[RAW]));
  check(`${set}: at least one raw value has a bracketed entry`, bracketed.length > 0, `${bracketed.length} of ${list.length}`);
  const withUrls = bracketed.filter(email => Array.isArray(email[AS_URLS]) && email[AS_URLS].length > 0).length;
  check(`${set}: each of those has a non-empty array under ${AS_URLS}`, withUrls === bracketed.length, `${withUrls} of ${bracketed.length}`);

  const encoded = list.filter(email => isText(email[RAW]) && ENCODED_WORD.test(email[RAW]));
  console.log(`INFO ${set}: raw values holding an encoded word: ${encoded.length}`);
  if (encoded.length === 0) {
    console.log(`INFO ${set}: no encoded word seen: this run has not shown that Fastmail returns them undecoded`);
    continue;
  }
  const differ = encoded.filter(email =>
    JSON.stringify(listUnsubscribeUrls(email[RAW], email[AS_URLS])) !== JSON.stringify(email[AS_URLS])).length;
  console.log(`INFO ${set}: of those, decoded value differs from asURLs: ${differ}`);
}
finish();
