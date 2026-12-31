# Development Rules

@CONTRIBUTING.md

## Building and testing, in practice

A new pin is proved by a lever that turns it red at that assertion. A lever that trips an earlier assertion proves nothing about a later one. A claim about a set (every call site, every tool, every field) is proved by enumerating the set, never by sampling it.

A guard that reads source as text is proved red by hand, with three levers: delete the pinned sentence from one of the sites it is asserted at; re-word the shared constant so the pinned phrase no longer appears while the site still carries a description; delete a whole property block so the site is gone rather than wrong. Run each lever until the guard fails at the assertion aimed at that case; the vacuity floor counts as an earlier assertion. Say in the commit message which levers went red and where.

Run levers with `node scripts/run-levers.mjs levers.json` rather than a runner of your own: it takes an array of levers (a find that occurs once in a target file, its replacement, a test file and a test-name pattern), applies each in turn, runs that test, restores the target byte for byte, and prints one line per lever for the commit message: RED with the failing test and its assertion's file:line, GREEN, THREW, TIMEOUT, or INVALID with the reason.

CI is the finish line, not the local suite. Nothing is required to pass before a push lands, so a red `main` is discovered rather than prevented: check the run after pushing (`gh run list --repo JonathanGodley/fastmail-mcp --limit 3`; `--commit $(git rev-parse HEAD)` narrows it to the push, and a short SHA there matches nothing).

## Review findings: where each disposition lands here

Where each finding's disposition lands in this repo:

- Tracked → a fork GitHub issue (`--repo JonathanGodley/fastmail-mcp`), never a code `TODO`.
- Consciously declined → an in-code comment for a local call, or the `docs/*` rationale files for a cross-cutting/accepted residual (e.g. the inherent path-guard TOCTOU limit).

A comment earns its place by changing what the next reader would do. `attachMailboxInfo` is the model: its comment says why the resolver neither throws nor omits. State a fact once, at the definition, and reference it from call sites; a decision nobody challenged needs no defence beside it. How the code got here belongs in the commit message and the issue; anything spanning several tools belongs in `docs/`. `node scripts/comment-share.mjs <commit>` measures a change against the file's own comment density; a figure far above it is nearly always restatement or history, not domain complexity - `/trim` is the pass that cuts it.

**Fix it; file it only when it pre-dates the change, or when its fix cannot land now and the build is sound without it.** A small defect with an obvious fix is fixed in the change in front of you, or, where nothing is in flight, in the pass that found it; a build that touches an area owns the defects it finds there. A pre-existing defect found during other work is filed first and closed by its fix, so the record shows it. A defect caused by the change in hand is fixed without an issue. A defect that would leave the merged build broken is never trackable: if it genuinely cannot be fixed now, the build does not merge and it goes to the operator. A finding is filed and left unfixed only when the work genuinely cannot land now: the fix is design work of its own (judged on the minimal fix, not the ideal one), it needs a decision with a real trade-off nobody has made, it is the residual half of a partly-fixed change, or the area is fenced off from the current session. A review that surfaces a question answers it or surfaces it to the operator; it does not file it. A symmetric case scoped out of a fix is a finding like any other and needs its own disposition. Upstream bookkeeping is exempt: the per-PR adoption issues and the sync's audit-ledger issue (`docs/upstream-sync.md`) are filed unfiltered.

Before a defect is filed or a fix for it is built, say whether Fastmail, or data that can be stored on the account, has been seen producing the case. A case produced only on the test server is put to the operator in one line, and is neither filed nor built until he rules. This covers a defect that pre-dates the change, not one the change in hand caused; and where what Fastmail does can be measured, it is measured before the case is put to him.

## Parallel work

Parallel work follows `/orchestrate`.

**Land a branch by MERGING it, and sweep for the worktree afterwards.** Re-applying a branch's changes as fresh commits on `main` leaves the branch tip unreachable from `main` forever, so nothing will report the work as landed and the worktree can never be cleaned up on that evidence. When a branch is landed, remove its worktree and delete the branch in the same breath. `.gitignore` excludes `.claude/*`, where the harness puts an isolated agent's worktree, so a leftover never appears in `git status`; `git worktree list` is the only thing that shows them. Run it before ending a session.

Split commits by concern, so each commit maps to the issue it closes.

## Releasing

Releases live on the fork (`origin` = `JonathanGodley/fastmail-mcp`). Pass `--repo JonathanGodley/fastmail-mcp` on every release, tag, and issue command. Cut a release only when the user asks for it. The step-by-step checklist (with the outward steps grouped behind a checkpoint) is the `/release` skill (`.claude/skills/release/SKILL.md`); this section is the rationale behind it.

Prefer batching related changes into one release: every shipped change pays the documentation and version-bump tax (see CONTRIBUTING.md), so bundling a cluster of related work amortizes it. Exception: a safety or security fix warrants its own immediate release even when small.

Release notes AND the git tag annotation message are consumer-facing: describe each change and cite its public `#issue`; never use internal plan codenames. Match the style of the existing fork releases.

## Match the Fastmail web app

Where a tool does something the Fastmail web app also does, it does it the way the app does: the same mail goes out, and the same records are written. Measure what the app does before choosing a default or a behaviour, and never derive it from the RFCs or the server alone. Where what the app or the server does has not been measured, measure it and match it; an unmeasured case is not refused and filed, and is not put to the operator as a choice. A departure from the app needs the operator's ruling.

## Where design rationale lives

Per-feature behaviour rationale lives in the relevant fork GitHub issue, e.g. `edit_draft` coupling (#4), reply-quote sanitiser posture (#7), the html→text fallback reject rule (#15), faithful draft recreate (#16), attachment confinement (#1). Cross-cutting rationale lives in `docs/*.md`, listed in CONTRIBUTING.md. `docs/fastmail-action-availability.md` is the authority for any "what does Fastmail mean by this verb" question; extend it by measuring a view, never by inferring from a role's name. Live measurements are made with the probes in `scripts/probes/` (see its README).

## Working with upstream

`upstream` = `MadLlama25/fastmail-mcp` (the fork's base); `origin` = `JonathanGodley/fastmail-mcp`. `gh` resolves bare commands to the fork: `gh repo set-default JonathanGodley/fastmail-mcp` is stored in this checkout (`remote.origin.gh-resolved`). Pass `--repo MadLlama25/fastmail-mcp` only when upstream is deliberately the target, such as reading their PRs for the adopt issues below, and never write there.

Strategy. The fork does not merge upstream. Upstream is read for ideas and security fixes, and anything worth having is reimplemented in the fork's style under a fork issue. Fixes are not offered back upstream.

Reading upstream: the `/release` skill carries the drift check, which lists what upstream has that the fork has not merged. A merge happens only when the operator asks for one; `docs/upstream-sync.md` is the method for it.

Adopting an upstream PR. File a fork issue for every open third-party upstream PR (every PR authored by someone other than us, excluding bot dependency bumps), one issue per PR, titled so it names the PR. Do NOT pre-filter by whether a PR looks worth carrying: the adopt-or-decline call is made *in the issue*. In the issue, capture what the PR adds and how it interacts with the fork's differentiators (especially response simplification: the fork trims the body from *output* but still *fetches* it, so "metadata-only / never-fetch" PRs are NOT redundant with us). Where the fork's structure has diverged, reimplement in the fork's style rather than cherry-pick verbatim. Link the upstream PR with the fully-qualified `MadLlama25/fastmail-mcp#NN` form (a bare `#NN` in a fork issue links to a fork issue).

⚠️ **A sync can close an unrelated fork issue.** Upstream's commits can carry closing keywords against upstream's own issue numbers, and a bare `Closes #NN` in one closes this repository's issue of the same number when the merge lands on `main`. So a CLOSED/COMPLETED state on a fork issue is not trustworthy without checking that the closing commit is actually about it. The mechanical guard is tracked as #158. When a fork commit cites an upstream issue, write `MadLlama25/fastmail-mcp#NN`, never a bare `#NN`.

The fork's OWN issues are fine for Claude to open, comment on, and close. Close a fork issue as part of shipping its fix, but validate first: confirm the fix is complete, genuinely resolves the issue, and is pushed to `origin/main`, then close with a commit-citing comment. A tagged release is NOT a precondition for closing.
