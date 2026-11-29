// What this probe settles (#48)
// -----------------------------
// delete_mailbox sends `Mailbox/set` destroy with `ifInState` (the state of its own Mailbox/get)
// and `onDestroyRemoveEmails: false`, after refusing a role, a missing `mayDelete`, any mail and
// any child. No other probe sends that request shape. This one settles, against the real account:
//
//   1. Fastmail accepts the guarded destroy: an empty scratch mailbox is deleted through the
//      BUILT server and is gone on a raw read.
//   2. A scratch mailbox holding one message is refused by the tool, and the mailbox and the
//      message are both still there afterwards.
//   3. Whether the Mailbox state moves when mail changes elsewhere. Each change is sent between
//      two state reads in ONE JMAP request, so real mail arriving cannot fall between them:
//      an idle control, a message created in another mailbox (what new mail arriving looks
//      like), a `$flagged` flip (no count changes) and a `$seen` flip (unread count changes).
//      If arrival moves the state, a delete racing new mail is refused "changed since they
//      were read", and the tool tells the caller to retry.
//   4. What Fastmail does with a stale `ifInState` on Mailbox/set destroy, sent raw after a
//      message is created in another mailbox: `stateMismatch`, or the destroy goes through.
//
// Checks 1 and 2 print PASS/FAIL; 3 and 4 print RECORD lines (an observation, not a pass mark).
// A "changed since they were read" answer in check 1 is itself a finding: it is RECORDed and the
// call retried, at most three times.
//
// Writes: up to four scratch mailboxes named `mcp-48-probe-<stamp>-*`, and three synthetic
// messages created with Email/set (never sent, from an address under `.invalid`). It flips
// `$flagged` and `$seen` on its own message in mailbox b, and sends a raw destroy with a stale
// `ifInState` for its own scratch mailbox d. The finally
// block destroys the messages and every scratch mailbox still standing, including on failure.
// Output carries no server-assigned id (each is replaced by a label) and no address.
//
// Run: python scripts/probes/run-probe.py delete-mailbox.smoke.mjs   (build first: npm run build)
import { createClient } from '../mcp-harness.mjs';
import { makeChecker, text, jsonOf } from './probelib.mjs';
import { getSession, jmap } from './jmaplib.mjs';

const STAMP = Date.now();
const PREFIX = `mcp-48-probe-${STAMP}`;
const { check, failures } = makeChecker();
const record = (label, extra) => console.log(`RECORD ${label} — ${extra}`);

const session = await getSession();
const acct = session.accountId;
const created = { mailboxes: [], emails: [] };
const labels = new Map([[acct, '<account>']]); // server-assigned id -> printable label
const scrub = s => {
  let out = String(s);
  for (const [id, label] of labels) out = out.split(id).join(label);
  return out.replace(/[^\s"'<>()]+@[^\s"'<>()]+/g, '<address>');
};

// A refusal reaches the harness as a JSON-RPC error (the call rejects) or as an isError result;
// both come back here as { refused: true, text }.
const tool = async (name, args) => {
  try {
    const r = await c.call(name, args);
    return { refused: !!r.isError, text: r.content.map(x => x.text).join('\n'), result: r };
  } catch (err) {
    const m = /^JSON-RPC error: (.*)$/s.exec(err.message);
    let msg = err.message;
    try { if (m) msg = JSON.parse(m[1]).message ?? msg; } catch { /* keep the raw message */ }
    return { refused: true, text: msg };
  }
};

const one = (body, callId) => {
  const entry = body.methodResponses.find(r => r[2] === callId);
  if (!entry) throw new Error(`no response for ${callId}`);
  return entry;
};

const createRawMailbox = async suffix => {
  const body = await jmap(session, [['Mailbox/set', { accountId: acct, create: { m: { name: `${PREFIX}-${suffix}` } } }, 'c']]);
  const id = one(body, 'c')[1].created?.m?.id;
  if (!id) throw new Error(`could not create scratch mailbox ${suffix}`);
  created.mailboxes.push(id);
  labels.set(id, `<mailbox-${suffix}>`);
  return id;
};

const fixture = (mailboxId, suffix) => ({
  mailboxIds: { [mailboxId]: true },
  keywords: { $seen: true },
  from: [{ name: 'Mailbox Delete Probe', email: 'probe@example.invalid' }],
  subject: `${PREFIX} fixture ${suffix}`,
  bodyStructure: { type: 'text/plain', partId: 'b' },
  bodyValues: { b: { value: 'Local fixture for the delete_mailbox probe. Never sent.\n' } },
});

const STATE_READ = callId => ['Mailbox/get', { accountId: acct, ids: [] }, callId];

let c;
try {
  c = createClient({ env: { ...process.env } });
  await c.init();

  // --- 1. the guarded destroy of an empty mailbox --------------------------------------
  const madeA = await tool('create_mailbox', { name: `${PREFIX}-a` });
  const A = madeA.refused ? undefined : jsonOf(madeA.text)?.id;
  check('create_mailbox made scratch mailbox a', !!A, madeA.refused ? scrub(madeA.text).slice(0, 200) : '');
  if (A) {
    created.mailboxes.push(A);
    labels.set(A, '<mailbox-a>');
    let del;
    for (let attempt = 1; attempt <= 3; attempt++) {
      del = await tool('delete_mailbox', { mailbox: A });
      if (!(del.refused && del.text.includes('changed since they were read'))) break;
      record(`delete_mailbox attempt ${attempt} refused as changed since read`, scrub(del.text).slice(0, 200));
    }
    let deleted;
    try { deleted = del.refused ? undefined : jsonOf(del.text)?.deleted; } catch { /* checked below */ }
    check('delete_mailbox deletes an empty scratch mailbox', !del.refused && deleted === A, scrub(del.text).slice(0, 240));
    const after = await jmap(session, [['Mailbox/get', { accountId: acct, ids: [A] }, 'g']]);
    const got = one(after, 'g')[1];
    check('the deleted mailbox is gone on a raw read', (got.notFound ?? []).includes(A) && got.list.length === 0,
      `list=${got.list.length} notFound=${(got.notFound ?? []).length}`);
  }

  // --- 2. a mailbox holding mail is refused -----------------------------------------------
  const madeB = await tool('create_mailbox', { name: `${PREFIX}-b` });
  const B = madeB.refused ? undefined : jsonOf(madeB.text)?.id;
  check('create_mailbox made scratch mailbox b', !!B, madeB.refused ? scrub(madeB.text).slice(0, 200) : '');
  let MSG_B;
  if (B) {
    created.mailboxes.push(B);
    labels.set(B, '<mailbox-b>');
    const madeMsg = await jmap(session, [['Email/set', { accountId: acct, create: { e: fixture(B, 'b') } }, 'e']]);
    MSG_B = one(madeMsg, 'e')[1].created?.e?.id;
    check('a synthetic message was created in mailbox b', !!MSG_B);
    if (MSG_B) {
      created.emails.push(MSG_B);
      labels.set(MSG_B, '<message-b>');
      const refusal = await tool('delete_mailbox', { mailbox: B });
      check('delete_mailbox refuses a mailbox holding one message',
        refusal.refused && /holds 1 message\b/.test(refusal.text), scrub(refusal.text).slice(0, 240));
      const still = await jmap(session, [
        ['Mailbox/get', { accountId: acct, ids: [B], properties: ['id', 'totalEmails'] }, 'm'],
        ['Email/get', { accountId: acct, ids: [MSG_B], properties: ['mailboxIds'] }, 'e'],
      ]);
      const box = one(still, 'm')[1].list[0];
      const msg = one(still, 'e')[1].list[0];
      check('after the refusal mailbox b still exists and holds its message',
        !!box && box.totalEmails === 1 && !!msg?.mailboxIds?.[B],
        `mailbox=${!!box} totalEmails=${box?.totalEmails} messageFiledThere=${!!msg?.mailboxIds?.[B]}`);
    }
  }

  // --- 3. does the Mailbox state move when mail changes? -----------------------------------
  const C = await createRawMailbox('c');
  const measure = async (label, changeCalls) => {
    const body = await jmap(session, [STATE_READ('s0'), ...changeCalls, STATE_READ('s1')]);
    const errors = body.methodResponses.filter(r => r[0] === 'error').map(r => r[1].type);
    for (const call of changeCalls) {
      const res = one(body, call[2])[1];
      if (res.created) for (const [k, v] of Object.entries(res.created)) {
        created.emails.push(v.id);
        labels.set(v.id, `<message-${k}>`);
      }
      const notDone = { ...(res.notCreated ?? {}), ...(res.notUpdated ?? {}) };
      if (Object.keys(notDone).length) errors.push(...Object.values(notDone).map(e => e.type));
    }
    const before = one(body, 's0')[1].state;
    const after = one(body, 's1')[1].state;
    record(`Mailbox state across ${label}`,
      errors.length ? `change not applied (${errors.join(', ')})` : before === after ? 'unchanged' : 'changed');
    return errors.length === 0 && before !== after;
  };
  await measure('nothing (idle control, two reads in one request)', []);
  const arrivalMoves = await measure('a message created in another mailbox (arrival)',
    [['Email/set', { accountId: acct, create: { arrival1: fixture(C, 'arrival1') } }, 'x']]);
  if (MSG_B) {
    await measure('a $flagged flip on an existing message (no count changes)',
      [['Email/set', { accountId: acct, update: { [MSG_B]: { 'keywords/$flagged': true } } }, 'x']]);
    await measure('a $seen flip on an existing message (unread count changes)',
      [['Email/set', { accountId: acct, update: { [MSG_B]: { 'keywords/$seen': null } } }, 'x']]);
  }

  // --- 4. a stale ifInState on Mailbox/set destroy ----------------------------------------
  const D = await createRawMailbox('d');
  const stale = one(await jmap(session, [STATE_READ('s')]), 's')[1].state;
  await measure('a second arrival, made after the state for the stale destroy was read',
    [['Email/set', { accountId: acct, create: { arrival2: fixture(C, 'arrival2') } }, 'x']]);
  const destroy = await jmap(session, [['Mailbox/set', {
    accountId: acct, destroy: [D], ifInState: stale, onDestroyRemoveEmails: false,
  }, 'd']]);
  const [kind, res] = one(destroy, 'd');
  const outcome = kind === 'error'
    ? `method error ${res.type}`
    : (res.destroyed ?? []).includes(D) ? 'destroyed'
      : `not destroyed (${res.notDestroyed?.[D]?.type ?? 'no reason given'})`;
  record('Mailbox/set destroy of an empty mailbox with a stale ifInState and onDestroyRemoveEmails false',
    `${outcome}${arrivalMoves ? '' : '; arrival did not move the state, so this state may not be stale'}`);
} catch (err) {
  check('the probe ran to its end', false, scrub(err?.message ?? String(err)).slice(0, 240));
} finally {
  // Each step isolated, so a failure in one cannot skip the next.
  if (created.emails.length) {
    try {
      const d = one(await jmap(session, [['Email/set', { accountId: acct, destroy: created.emails }, 'd']]), 'd')[1];
      console.log(`cleanup: destroyed ${d.destroyed?.length ?? 0} of ${created.emails.length} fixture message(s)`);
    } catch (err) { console.log(`CLEANUP FAILED for fixture messages: ${scrub(err?.message ?? err).slice(0, 160)}`); }
  }
  // Swept by name as well as by id, so a mailbox made but never tracked is still removed.
  try {
    const all = one(await jmap(session, [['Mailbox/get', { accountId: acct, ids: null, properties: ['id', 'name'] }, 'g']]), 'g')[1].list;
    for (const mb of all) {
      if (typeof mb.name === 'string' && mb.name.startsWith(PREFIX) && !created.mailboxes.includes(mb.id)) {
        created.mailboxes.push(mb.id);
        labels.set(mb.id, '<untracked-mailbox>');
      }
    }
  } catch (err) { console.log(`cleanup: the sweep by name failed: ${scrub(err?.message ?? err).slice(0, 160)}`); }
  if (created.mailboxes.length) {
    try {
      const d = one(await jmap(session, [['Mailbox/set', {
        accountId: acct, destroy: created.mailboxes, onDestroyRemoveEmails: true,
      }, 'd']]), 'd')[1];
      // A mailbox the probe already deleted comes back notFound, which is the expected state.
      const left = Object.entries(d.notDestroyed ?? {}).filter(([, e]) => e.type !== 'notFound');
      console.log(`cleanup: destroyed ${d.destroyed?.length ?? 0} scratch mailbox(es)` +
        (left.length ? `; NOT destroyed: ${left.map(([id, e]) => `${scrub(id)} ${e.type}`).join(', ')}` +
          ` (remove by hand: named ${PREFIX}-*)` : ''));
    } catch (err) { console.log(`CLEANUP FAILED for scratch mailboxes (named ${PREFIX}-*): ${scrub(err?.message ?? err).slice(0, 160)}`); }
  }
  if (c) c.close();
}

console.log(failures() === 0 ? '\nDELETE-MAILBOX: ALL PASS' : `\nDELETE-MAILBOX: ${failures()} FAILURE(S)`);
process.exit(failures() === 0 ? 0 : 1);
