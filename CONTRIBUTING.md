# Contributing

## Development rules

### Documentation ships with the change

Any change to a tool's behaviour, parameters or response format, and any added
or removed feature, updates two places in the same change, not as a follow-up:

1. the tool's `description` and `inputSchema` in its `src/index-*-tools.ts`
   module, which is what MCP clients see;
2. the reference under `docs/reference/`: the tool's entry in `tools.md` and any
   other section there the change touches. Adding or removing a tool also
   changes the tool list in `README.md`.

### What a tool description holds

A description says what the tool does, what it returns, how it fails, and every
rule whose breach succeeds silently: the call works and the caller is misled,
or something happens they did not expect. A rule whose breach is refused by an
error that names the fix needs only a clause. Rationale goes where "Where design
rationale lives" puts it (the tool's issue, or `docs/` when it spans tools), and
history goes in the commit message and the issue. A rule several parameters of
one tool share is stated once in that tool, and no tool may need another tool's
text to be used correctly; a rule several tools need is one shared constant.
Keep each tool's `description` within 4,096 characters: Claude Code cuts it
there when it loads tools upfront, and `built-server-tool-surface.test.ts` checks every tool.
Text a caller sees (a description, an error, a result) never cites an RFC by
number, names a stored iCalendar property, or uses capitals for emphasis;
`no-rfc-citation.test.ts` enforces all three.

### Response format

Every tool that returns email data uses the simplified format from
`src/email-formatter.ts`:

- `simplifyEmail()` for full emails and list items;
- empty, null and false fields are omitted to save tokens;
- the output is an allow-list: `simplifyEmail()` emits only the fields it
  names, so a JMAP property that is fetched but not mapped is dropped;
- every such tool accepts `raw: true` to bypass simplification and return the
  JMAP objects as fetched.

A successful result does not restate what the caller asked for or already knows
(which message it edited, that the expected thing happened). It carries only
what the caller cannot work out for itself, such as the size of a plain-text
part the server derived, and warnings when something did not go as asked.

### JMAP properties

All email list and search methods in `src/jmap-email-search.ts` request the same set
of `Email/get` properties. `getEmails()` and `searchEmails()` both run through
the shared `runFilteredQuery` helper, which sets `EMAIL_PROPERTIES_COMPACT`
once, so they stay in sync by construction. `getThread()` (full mode) and
`getEmailById()`, in `src/jmap-email-read.ts`, request extra body properties and must stay a superset of the
list set, so that `raw: true` returns a complete JMAP response. If you add a
property to one, add it to all.

When you append a method call to an existing batch (for example a trailing
`Mailbox/get` to resolve mailbox names), read its result with
`readListResultIfPresent` rather than a hard index. `getMethodResult` and
`getListResult` throw on a missing index, so a hard index would fail every test
that stubs only the original responses, and would fail in production against a
server that drops the trailing method.

A tolerant read must still never silently drop a promised field. A read tool
promises `mailboxes` and `roles`; when a mailbox id cannot be resolved to a
name, the id is reported in `unresolvedMailboxIds` rather than omitted (#53).
In general, when a resolution or enrichment cannot complete, either surface the
degradation explicitly or raise an error on a genuine failure. Do not weaken a
production behaviour to satisfy an under-stubbed test; fix the test.

The positional index reads are safe only because `Email/get`, `Mailbox/get`
and `Thread/get` each appear once per batch. JMAP (RFC 8620 section 3.4) returns
errors as `error` entries in place, so before using index reads on a batch where
a method could appear more than once or be reordered, match responses by call
id instead.

### A destroy must not remove what the server cannot recreate

A tool that irreversibly destroys a record refuses any record whose kind this
server's create tools cannot produce. The recovery echo a destroy returns
(`deletedCard`, for example) is only useful if a create tool can consume it.
That is why `delete_contact` refuses every card whose kind is not `individual`
(a contact group, an org, a location): `create_contact` has no `kind` or
`members` parameter, so it makes individuals only. `update_contact` refuses the
same kinds for the same reason, through the same shared message.

The test is the record kind, not its fields. Most real records carry fields the
create tool cannot set, such as a contact card's titles or photos; those are a
documented limit (see the echo bound in `docs/conventions.md`), not a reason to
refuse. When you add a delete path, check it against the create surface first,
and either refuse the kind that cannot be made or say plainly why the destroy is
still safe. For example, `delete_email` moves to Trash, so no content is lost,
but it writes `mailboxIds` as a whole value, so the message's other labels are
dropped (#123).

`delete_task` is the one exception. It removes a task in any shape, including
one `create_task` could not make, on the owner's ruling that these lists have
one user and that his own tools are their only writers. It returns the stored
record raw, so nothing stored is lost.

### Bumping the version

The version string is hand-edited in four places:

- `package.json`
- `manifest.json`
- the `Server` constructor in `src/index.ts`
- the `npx` pin example in `README.md` (`github:JonathanGodley/fastmail-mcp@v…`),
  set to the tag the release will push

Then run `npm install --package-lock-only` to carry it into
`package-lock.json`, which holds it twice. Never hand-edit the lockfile. The
`version sync` tests assert that all of these agree.

### Building and testing

The server runs from `dist/index.js`, not `src/`, so run `npm run build` after a
change. A running MCP client keeps serving the build it started with; reconnect
it, or exercise the change through the tests or `scripts/mcp-harness.mjs`.

Before committing, run:

```bash
npx tsc --noEmit
npm run typecheck:tests
npm test
```

`npm test` builds first (via `pretest`), because the `built-server-*.test.ts` files
spawn `dist/index.js` and check in a `before` hook that the build exists and is newer
than `src/`. When that hook throws, the runner reports the suite as cancelled
rather than failed, so a run without a build can look green.

`npm test` also checks every relative link and anchor in the docs;
`npm run check:links` runs that check alone and lists each bad link.

`npm test` runs through `scripts/run-tests.mjs`, which kills the run and every
process under it if it has not ended within ten minutes (`TEST_RUN_LIMIT_MS`
overrides that). Node's test runner can spin forever, holding a core and
growing without bound, after a test file's process stops partway through a
report, and no timeout inside the runner reaches it. Run the suite through
`npm test` rather than `tsx --test` directly, and if you kill a run yourself,
check that no `node --test` process is left behind.

Unless `CI` is set, a run has at most four test files in progress at once and
runs below normal priority, because several runs often share one desktop:
at Node's default of a file per core, less one, a single run measured 38% of
a 12-thread machine, and two at once took 3.5 minutes each against 86 seconds
alone. Four files cost that run 22 seconds. `npm test -- --test-concurrency=<n>`
sets another number.

A run at below normal priority beside sustained normal-priority work (a
mutation run, a build, tests started with `tsx --test` directly) gets little
processor, and a test with a deadline can then fail on correct code: the ones
in `test-run-limit.test.ts` and `built-server-*.test.ts` are the likeliest. Re-run
with `TEST_RUN_PRIORITY=normal` in the environment to tell that from a real
failure. `test-load.test.ts` is the exception: its inner runs test the lower
priority, so they keep it. The whole run can also reach the ten-minute limit
without being stuck (one took 520 seconds on a busy machine); `TEST_RUN_LIMIT_MS`
raises the limit.

Handler logic must be unit-testable. The `case` bodies in
`src/index-*-calls.ts` have no test harness, so a handler that does more than destructure and delegate
belongs in a function that takes an injected client, tested with a mock. The
model is `composeDraftEmail(args, client, attachDir)` in
`src/draft-email-handler.ts`: it takes a `DraftEmailClient` interface, which
`JmapClient` satisfies structurally, so its branches are covered by `npm test`
with no credentials or network.

A test of what the CalDAV library (tsdav) makes of a server's bytes on an event
read (a calendar-query or multiget REPORT) goes in one of the
`src/caldav-wire-*.test.ts` files, which drive the real library through
`makeFakeServerDAVClient` in `src/testing/caldav-fake-server.ts`. A test of what the calendar client makes of
the library's output stubs it through `makeMockDAVClient`, as
the `src/caldav-client-*.test.ts` files and `src/caldav-series-cap.test.ts` do. Writes are
stubbed in both styles.

A live run against a real account is a one-off check of externally observable
behaviour (for example a byte-identical attachment round-trip), never the only
test of logic that could be unit-tested. `scripts/mcp-harness.mjs` is the
reusable client for that: it spawns `dist/index.js` with `FASTMAIL_API_TOKEN` in
its environment and matches JSON-RPC responses by id.

### Mutation testing

Mutation testing changes a source line (a flipped condition, an emptied string)
and checks that some test fails. `npm run mutation -- <commit>` mutates only the
`src/` lines that commit changed; the commit must be `HEAD` and the tree clean.
`npm run mutation -- --base <ref>` mutates the `src/` lines changed between the
merge base of `<ref>` and `HEAD`, and `HEAD`, so a branch of several commits is
measured without squashing it; the tree must be clean.
`npm run mutation -- --all` mutates all of `src/`, reusing earlier results
through Stryker's incremental file in `reports/`. A surviving mutant is a line
no test notices changing: add or tighten a test rather than deleting the line.

A run tests mutants in parallel, one per worker. By default it uses a third of
the machine's logical cores as workers, rounded down, because several runs often
share one desktop: at half of a 12-thread machine's cores, one run of 140
mutants held 30% of the machine for its 12 minutes. End any of these commands
with `--concurrency <n>` to set the number. When `CI` is set and no number is
given, Stryker's own default applies, so the weekly workflow is not capped.

On an 8-core desktop a run opens with the whole suite once, which took 1 minute
40 seconds, and then took about 0.8 s a mutant (64 mutants in
`src/caldav-client.ts`, December 2026). A cold `--all` run (about 15,700
mutants) took 1 to 1.5 hours at 0.25 s a mutant; at 0.8 s, about 3.5 hours is
an estimate, not a timing. The per-mutant times are at
Stryker's default worker count, which is the cores less one (all of them at four or fewer), so expect each
to take roughly three times as long at a third of the cores. They also depend on
the file and on what else the machine is doing: the 140-mutant run above, at
six workers beside other work, opened with 3 minutes 52 seconds of suite and
then took about 3.6 s a mutant. Stryker
gives up on that opening run after 30 minutes, and then no mutant is tested.
`src/index.ts` and `src/index-*.ts` are never mutated. Each test process's heap is
capped at 1 GB, so a mutant that grows the heap without bound fails as a
RuntimeError instead of exhausting the machine.

To see which survivors a new or tightened test now kills, without re-running
Stryker, run `node scripts/recheck-mutants.mjs <report> [--ids <id>,...]
<test files...>` from the repo root: it applies each surviving mutant in turn to
the current tree, where lines may have moved since the report, runs the named
tests, restores the file, and prints one line per mutant (RED, GREEN, ERROR,
TIMEOUT, MOVED or AMBIGUOUS, or CHANGED when the one match it found is on a line
that differs from the report's, which never counts as a kill).

`.github/workflows/mutation.yml` runs the full set weekly, and on manual
dispatch, as four `--all --shard <i>/4` jobs that each carry their incremental
file forward from the newest run that uploaded one, whether or not that run
passed. A shard drops from that file every file it no longer owns, since a file
moves between shards as sizes change. Read the results in the run's
summary (counts, score and each surviving mutant) or in its report artifacts.
Survivors never fail the workflow; only an error running Stryker does.

### CI runs on Linux

`.github/workflows/test.yml` runs the build, a test-file count check,
`typecheck:tests` and `npm test` on ubuntu-latest across Node 20, 22 and 24, for
every push to `main` and every pull request. `npx-smoke.yml` packs the tarball
and boots the installed binary on the same matrix, and `secret-scan.yml` runs
the secret scanner.

A local pass on Windows or macOS is therefore not the finish line. Any fixture
whose arithmetic depends on path length, the path separator, line endings or
the host's time zone must derive its values at run time (for example from the
real `tmpdir()`) rather than assume them; a Windows temp path is far longer than
`/tmp`, and CI runs in UTC. A test that renders or parses a local date either
fixes the zone it uses or derives the expected value in the host's resolved
zone.

### Where design rationale lives

Why one tool behaves as it does is recorded in that tool's GitHub issue. Facts
that span several tools, or that describe the JMAP/Fastmail platform, live in
`docs/`:

- `docs/email-bodies.md`: the body-format model (HTML as the source of truth,
  text/plain as a derived fallback), `edit_draft` coupling, the identity
  signature, MIME-matched body extraction, and destroy-and-recreate.
- `docs/security-model.md`: path confinement for downloads and attachments.
- `docs/fastmail-action-availability.md`: what the Fastmail client offers on
  each screen and what each action actually does, measured rather than
  inferred.
- `docs/conventions.md`: the sending-identity model, lenient input coercion,
  the approval preview a client hook adds to a send or a delete,
  mailbox-query scoping, result serialisation, untrusted values in messages,
  calendar window bounds, free/busy handling, the quote sanitiser, and
  dependency and build notes.
- `docs/upstream-sync.md`: the method for a merge from upstream, which this
  fork does only when the operator asks for one.

`docs/reference/` is the user-facing reference for what each tool takes and
returns; the files listed above are rationale for maintainers.

Read the relevant file before re-deriving a decision, and add a new cross-tool
decision there rather than in a local note.

## Secret & PII protection

This repo has layered guards to keep credentials and personal information out of
commits and published artifacts. Please keep them working.

### Enable the git hooks (one-time, per clone)

```bash
git config core.hooksPath .githooks
```

That switches on three hooks, all of which run `scripts/scan-secrets.mjs`:

- **pre-commit** scans your staged content. It reads the staged blobs, not your
  working tree, so a secret you `git add` and then edit out of the working copy
  is still caught.
- **commit-msg** scans the commit message, which is the text `git log`, GitHub
  and every release note will show.
- **pre-push** scans everything the push would publish: the message and content
  of every commit not yet reachable from any remote-tracking ref, and the
  annotation of every tag. It is the backstop for the two things the commit
  hooks cannot see: a commit made with `--no-verify`, and a tag message (git
  has no hook that runs when a tag is created).

The hooks find the scanner relative to their own location, so `core.hooksPath`
can also be an absolute path. That is useful with `git worktree`: a relative
`.githooks` resolves inside each worktree and so runs whatever version of the
hooks that worktree's branch has, while an absolute path to the main checkout's
`.githooks` gives every worktree the same, current hooks.

### What the scanner checks

- **Credentials**: Fastmail API tokens (`fmu…`), `Bearer`/`Basic` auth values,
  and hardcoded `token`/`secret`/`password`/`api_key` assignments.
- **Personal information**: email addresses on any domain outside a small
  allowlist of placeholder/service domains (`example.com`, `fastmail.com`, …),
  and Australian mobile numbers (the shape a signature block carries).
- **Your own identifiers**, if you give it a local denylist (below).

A finding names the file (or message) and line and the rule that matched,
never the matched value: printing the value would put another copy of the
thing being protected into terminal scrollback and anything that captures it.
A denylist hit is reported
differently from a shape hit - it means a string you have declared must never
leave the machine reached a commit or message, so the output says to stop and
escalate rather than to rewrite and retry.

Run it manually anytime:

```bash
npm run scan:secrets
```

The same scan runs in CI (`.github/workflows/secret-scan.yml`) on every push and
pull request, so it catches anything the local hooks missed, and again as a gate
before the `.dxt` is packed.

Every run prints its own coverage: how many files it scanned, how many it
excluded by policy, and how many it could not read. A file it could not read
fails the run and is named in the output, because a gate that cannot see a file
should say so rather than report clean. If a genuinely binary file has to be
tracked, add its exact path to `BINARY_ALLOWANCES` in the script; that keeps
each blind spot written down instead of inferred from a filename.

### What the scanner does not cover

A clean run is a useful signal, not a guarantee.

**It never reads git history.** It only ever looks at the current staged content
or the current checkout. "Scan clean" says nothing about what is in earlier
commits, and a secret that was committed and later removed stays in history
until the history itself is rewritten. Removing a leaked credential from the
tree is not a substitute for revoking it.

**It does not read `dist/`, lockfiles, a packed `.dxt`, or untracked files.**
Build output and the lockfile are excluded by policy, and the file list comes
from git, so anything untracked is invisible to it. This matters most at release
time: the release workflow builds from a clean checkout, so untracked files
never exist there to be scanned in the first place. Anything you want checked
has to be tracked.

**The "example" skip is per matched substring, within one rule.** The hardcoded
assignment rule ignores a match containing an obvious placeholder (`process.env`,
`your-`, `example`, a run of `x` or `0`, and similar). That test runs against the
matched text alone and only for that rule, so a placeholder in one part of a
line does nothing for a real credential elsewhere on it, and nothing at all for
the token, `Bearer`, `Basic` or email rules.

**Unquoted assignments never match.** The assignment rule requires the value to
be in quotes, so `API_KEY=<value>` in shell, `.env` or YAML style is not
detected. Treat env-style files as unscanned.

**The `allowlist-secret` marker is line-total.** One marker silences every rule
on that line, including the personal-email and local-denylist checks, not only
the match you added it for. It also has to sit in a comment: the script looks
for `//`, `#`, `/*` or `<!--` earlier on the line, and ignores a marker that
falls inside the matched credential itself, so a value that happens to contain
the marker string cannot suppress itself. That check is textual rather than a
real parse of each language, so a `//` inside a string literal earlier on the
line still makes the rest of that line look like a comment. Put the marker at
the end of the line in a real comment and it behaves as documented.

**Two exempt domains are registered names.** `SAFE_EMAIL_DOMAINS` includes
`evil.com` and `other.com`, kept because attacker-domain fixtures only mean
something if the domain reads as hostile and real. Both are registered domains
that someone could hold an address at, so each one is a standing blind spot: a
genuine address at either would pass the scan. This is a deliberate trade, and
it is the reason the reserved suffixes in `RESERVED_TLDS` (`.example`,
`.invalid`, `.test`, `.localhost`) are preferred for new fixtures. Those
suffixes can never be delegated to anyone, so exempting them closes the whole
space rather than one name at a time, and costs no coverage. Do not add another
registered domain to the exempt list without weighing what it blinds.

**The local denylist is per-clone.** `.secret-scan-local.txt` is gitignored and
`git config secretscan.denylist` is local config, so your own strings are only
checked on the machine that has them. CI and other contributors' hooks run
without them.

**The push scan decides what is "new" by your remote-tracking refs.** A commit
already reachable from any fetched remote branch is treated as published and is
not rescanned, so a stale fetch can make the push scan skip commits that are in
fact new; `git fetch` before a push keeps it accurate. A merge commit is scanned
for its own resolutions only (the paths whose merged result differs from every
parent), since each merged commit is scanned as itself. And `git push
--no-verify` bypasses the push scan entirely, just as `git commit --no-verify`
bypasses the commit scans.

**Messages have no suppression marker.** The `allowlist-secret` marker works in
file content only. A commit or tag message that trips a rule is rewritten.

**It matches shapes, not meaning.** Every rule is a regular expression over a
single line. A credential in a format it has no rule for, or one split across
lines, passes.

### Triaging a hit

Every hit gets triaged, and there are only two outcomes. A true positive is
scrubbed from the tree, and if it was ever committed, the credential is revoked
or rotated as well. A hit is suppressed only once it is proven to be a synthetic
fixture, and the suppression carries a comment saying why it is safe, so the next
reader can check the reasoning instead of trusting the marker.

Never suppress a hit to get a commit through.

### Test fixtures must be synthetic

Never paste a real token, password, or personal email into a test, not even a
revoked one. Use obviously-fake values: addresses under `example.com` or one of
the reserved suffixes above, and zero-filled or `a`-filled token shapes. If a
synthetic value is unavoidably credential-shaped and the scanner flags it, put
`allowlist-secret` in a comment on that line, along with the reason it is safe:

```ts
const sample = 'fmu0-00000000-0000…'; // allowlist-secret (synthetic token shape)
```

### What a run against a real account may contribute

A probe or a live check reads a real account, and this repo is public. The test
for anything committed or posted publicly (a file, a code comment, a commit or
tag message, an issue, a pull request, a comment, a release note) is whether it
tells the reader how the server behaved or what the account holds.

How the server behaved may be published. That covers counts and sizes,
booleans, pass/fail, positions and offsets, status codes and error types, the
shape of an object, the date of the run, and any name the platform defines
(a property, a capability, a role or default mailbox name). It also covers a
property of a value without the value: its length, its form, whether it starts
with a non-ASCII character. A count or boolean qualifies only when the
condition behind it is generic or invented: "messages after a date floor" is,
"messages from a named person" is not. The account's configured time zone and
a bare date with nothing that identifies what fell on it may be published too.

What the account holds may not be published. That is any value read out of a
record that is not test data, other than a bare date: a subject, title, body
text, location, filename, sender, recipient or contact field; the time of a
message or event; a mailbox, label, keyword or calendar name the user chose.
It is also the account's own address, username, display name and signature,
and any id, UID, href or etag the server assigned. Where an example needs such
a value, invent one.

A record created only for testing, by hand or by a probe, is test data. Its
invented values, dates included, may be named; the values the server assigned
to it, and the account's own address on it, may not.

This governs what is published, not what a probe prints to the terminal of the
person running it. Several probes print account content there; quote from a
run only what this section permits.

### Local denylist for your own identifiers (optional but recommended)

To make the scanner also flag *your* real names, domains, addresses and
identifiers without publishing them, give it a local denylist: one literal
string per line, `#` for comments, matched as a case-insensitive substring.
There are two places it can live, and both are read if both exist:

```bash
# 1. A gitignored file in the repo root:
cp .secret-scan-local.txt.example .secret-scan-local.txt
# then add your strings, one per line

# 2. Any file outside the repo, named in local git config - useful when one
#    list is shared with other tooling on the machine, and because local git
#    config is shared by every worktree of the clone:
git config secretscan.denylist /path/to/your/denylist.txt
```

A configured list that cannot be read fails the scan rather than being skipped,
so a moved file shows up as a loud failure, not a quiet loss of coverage.
Because the match is a substring, keep entries specific: a short surname that
is also an ordinary word will flag unrelated text.

### Packaging

The published `.dxt` is built from `dist/` plus runtime dependencies only.
`.dxtignore` excludes `src/`, all `*.test.*` files, scripts, and CI config, so
source and test files never ship inside a release binary.

## Reporting problems

Issues and pull requests for this fork go to
[JonathanGodley/fastmail-mcp](https://github.com/JonathanGodley/fastmail-mcp).
If you have found a credential or personal datum that reached a published
artifact, please report it there rather than opening a public pull request that
points at it.
