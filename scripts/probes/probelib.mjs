// Shared helpers for the live probes: PASS/FAIL harness and MCP response parsing.

// One PASS/FAIL line per check; failures() feeds the exit code.
//
// ARGUMENT ORDER: check(label, ok, extra) - the LABEL comes first. probe-exact-instance.mjs
// carries its own `check(ok, label)` with the first two inverted, so moving a line between it
// and this harness silently turns every assertion into a check of a truthy string. Convert
// call sites to this order; do not adapt this signature, which every other probe imports.
export function makeChecker() {
  let fails = 0;
  const check = (label, ok, extra = '') => {
    console.log(`${ok ? 'PASS' : 'FAIL'} ${label}${extra ? ' — ' + extra : ''}`);
    if (!ok) fails++;
  };
  return { check, failures: () => fails };
}

/** A function that takes urls, `/dav/` paths, the login and every address out of what a probe prints.
 *  With `keepInvalid`, an address at `.invalid` stays, but not a url that holds one. `gathered` is
 *  the caller's array of further values to take out; it may grow after this call. */
export function makeRedact(login, { keepInvalid = false, gathered = [] } = {}) {
  const spellings = [login, encodeURIComponent(login)].map(spelling => spelling.replace(/[.*+?^${}()|[\]\\]/g, String.raw`\$&`));
  const anyLogin = new RegExp(spellings.join('|'), 'gi');
  // Stands for the login until the end: an apostrophe in it would end a url early.
  const mark = '\u{E000}';
  // With two signs, the part before the last can be a real address.
  const isInvalid = address => /\.invalid$/i.test(address) && address.split(/@|%40/i).length === 2;
  // The whole run around a sign goes, but for closing punctuation: a cut or non-ASCII address does not
  // look like one. `@type`, with nothing before its sign, stays.
  const hideAddress = (run) => {
    if (!/.(?:@|%40)/.test(run)) return run;
    const rest = run.replace(/[A-Z0-9._%+-]+(?:@|%40)[A-Z0-9.-]+\.[A-Z]{2,}/gi, address => (isInvalid(address) ? '' : address));
    if (keepInvalid && !/@|%40/.test(rest)) return run;
    let end = run.length;
    while ('.,)]}!?'.includes(run[end - 1])) end--;
    return `<email>${run.slice(end)}`;
  };
  // Urls and hrefs go whole, since their path segments are the server's. An address can be
  // percent-encoded.
  const shared = s => String(s)
    .replace(anyLogin, mark)
    .replace(/https?:\/\/[^\s"'<>]+/gi, '<url>').replace(/\/dav\/[^\s"'<>]*/gi, '<path>')
    .replace(/[^\s<>"';:]+/g, hideAddress)
    .replaceAll(mark, '<account>');
  // After the shared pass: a path or url taken out first would leave its tail printed. That pass can
  // change part of a gathered value, so each is looked for in both forms, the longest first, except
  // one that is now a stand-in alone.
  const values = () => [...new Set(gathered.filter(Boolean).flatMap(v => [String(v), shared(v)]))]
    .filter(v => !/^<\w+>$/.test(v)).sort((a, b) => b.length - a.length);
  return s => values().reduce((out, v) => out.replaceAll(v, 'REDACTED'), shared(s));
}

// PROVENANCE for a probe that deletes a whole calendar collection: only a collection whose last
// path segment starts with the probe's own prefix is eligible to be written into or deleted.
//
// `isMinted` reads that segment alone. `isMintedUnder` also wants the server's own origin and the
// account's calendar home as the collection's parent; it throws when it is given no home.
export function mintedPath(prefix) {
  // Decoded one by one, so that an encoded slash cannot make two segments of one.
  const segmentsOf = url => new URL(url).pathname.split('/').filter(Boolean).map(decodeURIComponent);
  return {
    isMintedUnder: (url, root, home) => {
      const segments = segmentsOf(url);
      const parent = segmentsOf(home);
      return [url, home].every(u => new URL(u).origin === new URL(root).origin) &&
        segments.length === parent.length + 1 && parent.every((segment, i) => segment === segments[i]) &&
        segments.at(-1).startsWith(prefix);
    },
    mintedSegment: () => `${prefix}${Date.now()}`,
    isMinted: url => {
      const segments = new URL(url).pathname.split('/').filter(Boolean);
      return (segments.at(-1) ?? '').startsWith(prefix);
    },
  };
}

// First content item's text from an MCP tool result.
export const text = r => r?.content?.[0]?.text ?? '';

// Extract the first complete JSON value from a response that may wrap it in prose (list
// tools emit a summary line before the payload and notes after it).
//
// Walks bracket depth with string state, so it ends the payload at ITS OWN closing bracket:
// slicing to `lastIndexOf(']')` would take a bracket in trailing prose, and a bracket inside
// a string VALUE would end the slice early. Candidate openers are tried in order because
// prose before the payload can contain a bracket too; one that does not parse means the
// payload starts later.
export const jsonOf = t => {
  for (let from = 0; from < t.length; from++) {
    const s = Math.min(...['[', '{'].map(ch => { const i = t.indexOf(ch, from); return i < 0 ? Infinity : i; }));
    if (!Number.isFinite(s)) break;
    from = s;
    let d = 0, inStr = false, esc = false;
    for (let i = s; i < t.length; i++) {
      const ch = t[i];
      if (esc) { esc = false; continue; }
      if (inStr && ch === '\\') { esc = true; continue; }
      if (ch === '"') { inStr = !inStr; continue; }
      if (inStr) continue;
      if (ch === '[' || ch === '{') d++;
      else if (ch === ']' || ch === '}') {
        if (--d === 0) {
          try { return JSON.parse(t.slice(s, i + 1)); } catch { /* prose, not a payload: try the next opener */ }
          break;
        }
      }
    }
  }
  throw new Error('no JSON found in: ' + t.slice(0, 120));
};

// Draft id from create/edit responses ("Email ID: X" / "New Email ID: X").
export const idOf = t => t.match(/[Ee]mail ID: ([A-Za-z0-9_-]+)/)?.[1];

// Raw html + non-html-derived text of an email, joined over bodyValues.
export const rawBodies = async (c, id) => {
  const r = await c.call('get_email', { emailId: id, raw: true });
  const raw = jsonOf(text(r));
  // Classify by the part's own media type, NOT by which list it appears in: with only one
  // alternative, JMAP lists that single part in BOTH htmlBody and textBody, so reading
  // htmlBody as "the html" reports a plain-text draft as html-with-no-text.
  const partsOfType = (parts, wanted) => (parts ?? [])
    .filter(p => (p.type || '').toLowerCase() === wanted)
    .map(p => raw.bodyValues?.[p.partId]?.value ?? '')
    .join('');
  return {
    html: partsOfType(raw.htmlBody, 'text/html'),
    txt: partsOfType(raw.textBody, 'text/plain'),
  };
};
