// Does Fastmail accept the raw header form `header:List-Unsubscribe` beside
// `header:List-Unsubscribe:asURLs` in one Email/get, and return it under that key (#293)?
// The reads that return `listUnsubscribe` now ask for both, so a refusal would break them all.
//
// It also counts the raw values that hold an encoded word, and how many of those the built
// `listUnsubscribeUrls` reads differently from the server's asURLs value. When none holds
// one, the run has not shown that Fastmail returns encoded words undecoded, and says so.
//
// Raw JMAP with the BUILT property list, so run `npm run build` first. READ-ONLY:
// Email/query (limit 10) and Email/get. Prints booleans, counts and error types only, never
// a header value, URL, address, subject or id.

import { getSession, AUTH } from './jmaplib.mjs';
import { makeChecker } from './probelib.mjs';
import { EMAIL_PROPERTIES_COMPACT } from '../../dist/jmap-client.js';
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

check('the built property list asks for both forms', [RAW, AS_URLS].every(p => EMAIL_PROPERTIES_COMPACT.includes(p)));

const query = await call('Email/query', { filter: { header: ['List-Unsubscribe'] }, limit: 10 });
check('Email/query filtered on the header: accepted', query.ok, query.type);
if (!query.ok) finish();
const { ids } = query.result;
check('at least one message carries the header', ids.length > 0);
if (ids.length === 0) finish();

const get = await call('Email/get', { ids, properties: [...EMAIL_PROPERTIES_COMPACT] });
check('Email/get with both header forms: accepted', get.ok, get.type);
if (!get.ok) finish();
const { list } = get.result;
check('Email/get returned a message', list.length > 0);
console.log(`INFO messages read: ${list.length}`);

const raws = list.map(email => email[RAW]);
const present = raws.filter(raw => typeof raw === 'string' && raw !== '').length;
check(`every message has a non-empty string under ${RAW}`, present === list.length, `${present} of ${list.length}`);
const bracketed = raws.filter(raw => typeof raw === 'string' && raw.includes('<')).length;
check('at least one raw value contains "<"', bracketed > 0, `${bracketed} of ${list.length}`);

const encoded = list.filter(email => typeof email[RAW] === 'string' && email[RAW].includes('=?'));
console.log(`INFO raw values holding an encoded word: ${encoded.length}`);
if (encoded.length === 0) {
  console.log('INFO no encoded word seen: this run has not shown that Fastmail returns them undecoded');
} else {
  const differ = encoded.filter(email =>
    JSON.stringify(listUnsubscribeUrls(email[RAW], email[AS_URLS])) !== JSON.stringify(email[AS_URLS])).length;
  console.log(`INFO of those, decoded value differs from asURLs: ${differ}`);
}
finish();
