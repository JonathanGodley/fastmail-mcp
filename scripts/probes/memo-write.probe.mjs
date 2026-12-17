// Can this server's API token write a Fastmail memo that Fastmail's own clients treat as one
// (#266)? A memo is an ordinary message in the role=memos mailbox; this probe writes one with
// Email/set create, in the shape the web client writes, against a synthetic Inbox fixture.
//
// The web client's shape (read off a memo it wrote, 2026-12-17): keywords $memo, $seen and
// $x-me-annot-2; one text/plain part; In-Reply-To = the annotated message's Message-ID; the
// annotated message's own subject (no "Re:"); headers X-ME-Memo-For = its blobId and
// X-ThreadId = its threadId; From = a sending identity; and $hasmemo set on the annotated
// message. `--minimal` keeps the From, keywords, mailbox and In-Reply-To but uses a "Re:"
// subject and drops both headers and $hasmemo: the shape that Fastmail files in the right
// thread but that the official MCP does not show and the web client opens empty.
//
// Whether a client SHOWS the memo cannot be checked from here: run with `--keep`, open the
// fixture (subject "zz-memo-probe fixture") in the web client or read it with the official
// MCP's read_email, then run `cleanup`. Without `--keep` both messages are destroyed in finally.
//
// Run: python scripts/probes/run-probe.py memo-write.probe.mjs [--minimal] [--keep]
//      python scripts/probes/run-probe.py memo-write.probe.mjs cleanup
import { writeFileSync, readFileSync, existsSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { getSession, jmap } from './jmaplib.mjs';
import { makeChecker } from './probelib.mjs';

const args = process.argv.slice(2);
const STATE = join(tmpdir(), 'fastmail-mcp-memo-probe.json');
const TAG = 'zz-memo-probe';
const SUBMISSION = 'urn:ietf:params:jmap:submission';
const { check, failures } = makeChecker();
const res = (b, i) => { const e = b.methodResponses[i]; if (e[0] === 'error') throw new Error(JSON.stringify(e[1])); return e[1]; };

const s = await getSession();
const destroy = async ids => {
  const d = res(await jmap(s, [['Email/set', { accountId: s.accountId, destroy: ids }, 'd']]), 0);
  console.log(`destroyed ${(d.destroyed ?? []).length} of ${ids.length}`);
};

if (args[0] === 'cleanup') {
  if (!existsSync(STATE)) { console.log('no kept fixtures recorded; nothing to clean'); process.exit(0); }
  await destroy(JSON.parse(readFileSync(STATE, 'utf8')).ids);
  rmSync(STATE);
  process.exit(0);
}

const minimal = args.includes('--minimal'), keep = args.includes('--keep');
const mbs = res(await jmap(s, [['Mailbox/get', { accountId: s.accountId, properties: ['id', 'role'] }, 'm']]), 0).list;
const inbox = mbs.find(m => m.role === 'inbox'), memos = mbs.find(m => m.role === 'memos');
if (!inbox || !memos) { console.error('need an Inbox and a role=memos mailbox'); process.exit(1); }
const idn = res(await jmap(s, [['Identity/get', { accountId: s.accountId }, 'i']], [SUBMISSION]), 0).list[0];
if (!idn) { console.error('the account has no sending identity to put in From'); process.exit(1); }

const ids = [];
try {
  const fixMid = `${TAG}-${Date.now()}@example.invalid`;
  const c = res(await jmap(s, [['Email/set', { accountId: s.accountId, create: { f: {
    mailboxIds: { [inbox.id]: true }, keywords: { $seen: true },
    from: [{ email: 'probe@example.invalid', name: 'Memo Probe' }], to: [{ email: 'probe@example.invalid' }],
    subject: `${TAG} fixture`, messageId: [fixMid],
    bodyValues: { b: { value: 'Synthetic fixture for the memo write probe.' } }, textBody: [{ partId: 'b', type: 'text/plain' }],
  } } }, 'c']]), 0);
  if (!c.created?.f) throw new Error('fixture create failed: ' + JSON.stringify(c.notCreated));
  const fixId = c.created.f.id;
  ids.push(fixId);
  const f = res(await jmap(s, [['Email/get', { accountId: s.accountId, ids: [fixId], properties: ['threadId', 'blobId', 'subject'] }, 'g']]), 0).list[0];

  const memo = {
    mailboxIds: { [memos.id]: true }, keywords: { $memo: true, $seen: true, '$x-me-annot-2': true },
    from: [{ email: idn.email }], subject: minimal ? `Re: ${f.subject}` : f.subject, inReplyTo: [fixMid],
    bodyValues: { b: { value: 'zz memo probe text' } }, textBody: [{ partId: 'b', type: 'text/plain' }],
    ...(minimal ? {} : { 'header:X-ThreadId:asText': f.threadId, 'header:X-ME-Memo-For:asText': f.blobId }),
  };
  const m = res(await jmap(s, [['Email/set', { accountId: s.accountId, create: { m: memo },
    ...(minimal ? {} : { update: { [fixId]: { 'keywords/$hasmemo': true } } }) }, 'c']]), 0);
  check(`${minimal ? 'minimal' : 'web-shaped'} memo accepted`, !!m.created?.m, m.notCreated ? JSON.stringify(m.notCreated) : '');
  if (!minimal) check('$hasmemo set on the annotated message', fixId in (m.updated ?? {}), m.notUpdated ? JSON.stringify(m.notUpdated) : '');
  if (m.created?.m) {
    ids.push(m.created.m.id);
    const g = res(await jmap(s, [['Email/get', { accountId: s.accountId, ids: [fixId, m.created.m.id], properties: ['id', 'threadId', 'keywords'] }, 'g']]), 0).list;
    const [fx, mm] = [g.find(x => x.id === fixId), g.find(x => x.id !== fixId)];
    check('memo filed in the annotated message\'s thread', fx.threadId === mm.threadId);
    check('server added $x-me-annot-2 to the annotated message', !!fx.keywords['$x-me-annot-2']);
    console.log('annotated message keywords:', Object.keys(fx.keywords).sort().join(' '));
  }
} finally {
  if (keep && ids.length) {
    writeFileSync(STATE, JSON.stringify({ ids }));
    console.log('KEPT: open "zz-memo-probe fixture" in a client, then run this probe with `cleanup`.');
  } else if (ids.length) await destroy(ids);
}
process.exit(failures() ? 1 : 0);
