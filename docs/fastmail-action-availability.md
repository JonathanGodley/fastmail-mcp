# What the Fastmail client offers and writes

Fastmail's client is the only written-down statement of Fastmail's own semantics. JMAP permits far
more than the client does, Cyrus (the server Fastmail runs) implements almost none of the policy,
and Fastmail's own MCP publishes tool *descriptions* rather than behaviour. So when this server
needs to know what an action means — not what the protocol allows — the answer comes from measuring
the client.

A message or description that sends the caller to the Fastmail web interface, or to a Fastmail
client, to act on a message, event, contact or mailbox does so only where this file records that
action as measured there; otherwise it says what this server will not do and stops. Setup steps,
such as creating an API token or changing an account setting, are outside this rule.

## How these were measured

Two independent methods, and a row is only trusted where they agree:

1. **The client's own action lists** — the toolbar plus the **More** menu, read off screenshots of a
   real account, one screen at a time.
2. **Live JMAP diffs** — perform the action in the client, then read the message's `mailboxIds`
   before and after, plus the per-mailbox `totalEmails` counts.

Everything below was measured on **one account, in labels mode**, in August 2026. Folders mode was
not measured and is called out where it would differ.

### Conversation grouping changes the unit, not the rule

Every tool in this server acts on a **message**. The client's unit of action is a *per-user display
setting*: with conversation grouping on the toolbar acts on the whole conversation, with it off the
toolbar acts on a single message. Neither is the client's behaviour - each account is configured one
way or the other, so there is no default mode to treat as canonical and no way to infer which one a
caller is looking at. Both were measured on the same thread, on 16 August 2026.

**Grouped.** Every message filed in the Inbox and one user label, archived with one click on the
thread. Every message came back filed in that label alone: none kept an Inbox membership, and
**none gained Archive**.

**Individual.** The same thread restored to the Inbox plus that label, with a single message
archived. That message came back in the label alone; the others were left in the Inbox plus the
label, untouched.

Three things follow.

1. **The rule is the same in both modes**, and it is the rule in the effect table below: remove the
   Inbox membership, keep everything else, add Archive only when removing the Inbox would leave the
   message filed nowhere.
2. **A grouped Archive is not a move to Archive.** "Move every message in the thread to the Archive
   folder" is refuted outright - the label survived and Archive was never added.
3. **Grouping decides the fan-out, and only the fan-out.** Grouped, the rule is applied to every
   message in the conversation. Individual, it is applied to the one message and its siblings are
   left alone.

**What that means for this server.** `archive_email` acts on the ids it is given, which reproduces
the ungrouped behaviour exactly, siblings included. Against a grouped account it *under-archives*:
called with one message id it clears that message and leaves the rest of the conversation in the
Inbox, so the thread goes on showing in the Inbox list.

Since the setting is per-user and undetectable here - the same blind spot as labels-versus-folders
mode (fork #122) - a caller cannot resolve this by knowing the mode, only by knowing the intent. If
the intent is to archive a conversation, pass every message id in it; `get_thread` lists them.

**Residual.** Every message in the grouped fixture had identical filing, so it does not separate
"apply the per-message rule to each member independently" from "remove the Inbox from every member,
and add Archive only if the *thread* would otherwise be filed nowhere". The two differ only for a
thread whose members are filed differently from one another, say one message in Inbox plus a label
and another in the Inbox only. The individual-mode result makes the per-message form the better
supported reading, and it is the one implemented.

## Availability: where Archive is offered

Every role mailbox on the account was measured except `archive` and `memos`, which are marked
**unmeasured**.

| Message state / view | Actions offered | Archive? |
| --- | --- | --- |
| Inbox (`inbox`) | Archive · Delete · Snooze · Labels · Move to · More{Mark unread, Pin, Notify, Mute, Forward as attachment, Report spam, Report phishing} | **yes** |
| Inbox + Trash, viewed from the Inbox (see the caveat below) | Archive · Delete · Snooze · Labels · Move to · More | **yes** |
| Sent (`sent`) | Delete · Snooze · Labels · Move to · More{Mark unread, Pin, Notify, Mute, Forward as attachment} | no |
| Drafts (`drafts`) | Discard Draft · Snooze · Labels · Move to · More{Pin, Notify, Mute} | no |
| Scheduled (`scheduled`) | Cancel send · Labels · More{Mark unread, Pin, Notify, Mute} | no |
| Snoozed (`snoozed`), viewed from inside a label | Remove label · Delete · Snooze · Labels · Move to · More{Mark unread, Pin, Notify, Mute, Forward as attachment} | no |
| Spam (`junk`) | Delete permanently · Not spam · Move to · More | no |
| Trash (`trash`) | Delete permanently · Undelete · Move to · More | no |
| A label / All mail (`role: null`), message carries no other role | as Inbox, plus Remove label | yes, and it no-ops if the message is not in the Inbox |
| A label / All mail, message ALSO in `snoozed` | Remove label · Delete · Snooze · Labels · Move to · More | no (this is the `snoozed` row above, measured from inside a label) |
| A label / All mail, message also in one of the other five refusing roles | **unmeasured** | unmeasured |
| `archive`, `memos` | **unmeasured** | unmeasured |

The toolbar is therefore neither purely per-view nor purely per-message-role: a snoozed message
hides Archive even when viewed from inside a label.

That `snoozed` row is the ONLY refusing role measured from inside a label view. Whether a label
view also hides Archive for a message that is in Sent, Drafts, Scheduled, Spam or Trash is
unmeasured, and is not to be inferred from the `snoozed` row (see "Extending this file").
`src/jmap-archive-rules.ts` cites this table as the evidence that its refusal set is exactly the set
that was measured.

**Role mailboxes are not uniformly exclusive.** Messages filed in both `snoozed` and `sent` were
observed on this account, so "which refusal applies" is a live case rather than a hypothetical. Inbox
and Trash are the two that do behave exclusively.

When a message is in two refusing roles, this server picks the first in the fixed order
`trash, junk, drafts, scheduled, sent, snoozed`, so the `snoozed`+`sent` message above is refused
as **sent**. That ordering is a tiebreak for a deterministic message, not a claim about which
state the client considers primary - nothing here measures that. Note the consequence: the
message gets the Sent refusal rather than the Snoozed one. Both name `move_email`, but only the
Snoozed one says that the move also clears the snooze, which Fastmail does when a message leaves
Snoozed (measured by `scripts/probes/snooze-write.probe.mjs`; upstream Cyrus refuses that move).

### Caveat on the Inbox + Trash row

That row was produced artificially, by cross-filing a message into Inbox and Trash with
`add_labels` and opening it from the Inbox. Archive is offered, and Trash is not shown as a chip -
only `Inbox ×`.

But **the client cannot produce that state**. Fastmail's own Delete is a whole-value replace: the
same message, deleted from the client, came back as `roles: ["trash"]` with the Inbox membership
gone. Trash is a folder in Fastmail's model, not a label. Corroboration: every message then in the
Inbox carried `roles: ["inbox"]` and nothing else.

So the toolbar shown for Inbox + Trash is the Inbox view's *default*, not a considered answer, and
it cannot settle whether the Inbox test should come first. This server puts the Inbox test first
anyway — that is **our** decision, justified by being what the client rendered when confronted with
the state and by being the least surprising reading of "archive this", not by parity. That this
server can manufacture the state at all is tracked separately (fork #124; the label tools joining
the role-mailbox guard is #133, the general destination guard is #43).

## Availability: what the two message-action pickers offer

The toolbar's **Labels** and **Move to** entries each open a picker. Both were opened on the **same
single message**, on 22 August 2026, on the same account and in the same labels mode as everything
above. The rows below are what each open picker contained, read off the screen. **Nothing in either
picker was clicked**, so this section measures what is offered and not what choosing it does.

| Entry | In **Labels** | In **Move to** |
| --- | --- | --- |
| `Inbox` | yes, with a checkbox, ticked for a message in the Inbox | yes |
| `Archive`, `Drafts`, `Sent`, `Spam`, `Trash` | **no** | yes |
| `Snoozed`, `Scheduled` | **no** | yes, but rendered **greyed out** |
| The account's user labels | yes, each with an unticked checkbox | yes |
| Create affordance | "Create label…" | "Create…" |

**Move to** lists the eight role folders first, in the order `Inbox, Snoozed, Archive, Drafts,
Scheduled, Sent, Spam, Trash`, then the user labels, then the create affordance. Each role folder
carries its own glyph and the user labels carry a tag glyph, so the client draws the two kinds as
different kinds of thing. Only `Snoozed` and `Scheduled` are greyed; the other six role folders are
rendered live.

**The finding: a role mailbox is not a label, and Inbox is the sole exception.** `Inbox` is the only
mailbox that appears in *both* pickers, so it is the one mailbox belonging to both namespaces. "Move
to" is the folder namespace, "Labels" is the label namespace, and every other role mailbox sits in
the folder namespace alone - a message cannot be given Archive, Trash, Spam, Drafts, Sent, Snoozed
or Scheduled the way it is given a label, because the client never offers it. The Inbox + Trash
caveat above reached the same conclusion for Trash alone.

**Corroboration, by the second method.** The greying matches the live JMAP probe recorded in fork
issue #43, which moved a message into each destination in turn and found `scheduled` and `snoozed` -
and only those two - rejected by the server. That probe sorted the destinations into four groups:
server-protected (`scheduled`, `snoozed`), accepted-but-corrupting (`drafts`, `sent`),
destructive-or-spam (`trash`, `junk`), and normal (`archive`, `inbox`, a user label). The client
greys exactly the server-protected pair and offers the other six live.

**What the greying does NOT settle.** That greyed means "not a valid manual destination" is a
*reading* of the pixels, corroborated by #43 but not measured: neither greyed entry was clicked, so
whether the client swallows the click, shows an error, or acts anyway is **unmeasured**. Two further
things are unmeasured and are called out rather than left blank: folders mode, where the label
namespace does not exist at all; and the conversation-grouping axis, since both pickers were opened
on a single message. The grouping section above measured Archive, not the pickers, so it does not
settle whether a grouped account applies a picker choice to every message in the conversation.

## Effect: what Archive does when it is offered

| Message is filed in | Archive does | Evidence |
| --- | --- | --- |
| Inbox + a label | Inbox removed, label kept, **Archive not added** | a newsletter went from the Inbox plus a user label to that label alone, keywords unchanged |
| Inbox only | **Moves to Archive** | the Inbox and Inbox-only counts each fell by one, and the Archive count rose by one |
| A label only, no Inbox | **Nothing**; the UI says "already archived" | re-archiving changed no mailbox and no count |

Account-wide corroboration for the first row: `Email/query` for "in Archive AND in at least one
other mailbox" matches **none of the Archive's messages**. Fastmail never creates an Archive-plus-label message.

**Mode dependence.** Fastmail's own MCP describes the operation as "in folders mode the emails are
moved to the Archive folder; in labels mode the Inbox label is removed and any user-applied labels
are preserved" (its `tools/list` description of `archive_email`). The rows above are labels mode. In folders mode
every message has a single membership, so the Inbox-plus-others case cannot arise and the
Inbox-only case is already correct; the no-op row is the one that would differ. This server does not
detect the mode (fork #122).

## What the server does NOT settle

Grepping Cyrus's `imap/jmap_mail.c` for `archive` returns exactly one hit — `list-archive` at line
628, an RFC 2369 header name — and no `\Archive` hit at all. **Cyrus has no archive concept.**
Archiving is entirely client policy expressed as `Email/set` on `mailboxIds`, which is why the
client is the authority here and reading the server source cannot substitute for measuring it.

## What is NOT known about Fastmail's own API

What is known of it comes from `scripts/dump-official-surface.mjs`, which calls only `tools/list` and
deliberately makes no `tools/call`, so it records Fastmail's tool *description* and never their
behaviour. Their `archive_email` documents no refusal and is annotated `idempotentHint=true`, but
absence of a documented refusal is not evidence of no refusal — do not cite it as a contrast with
the client. Settling it needs a real call against their endpoint.

## Authoring: what the client writes for a calendar event

This section measures what the client *writes*: its stored bytes are the reference for what this
server's write path should author. Nothing here is inferred from what iCalendar permits; RFC 5545
allows floating time, UTC and offsets, and the events measured here are scheduled with none of them,
apart from a series' `UNTIL` and one floating start on an edited occurrence.

**Method, and the instrument.** Six reference events were authored in the Fastmail **mobile** app on
22 August 2026, one per shape below, and the stored iCalendar was fetched back over CalDAV the same
day. Four further events were authored in the **web** client on 23 August 2026 and fetched back the
same way, covering the recurrence and DST shapes the first pass left open. The rows are recorded as
the client's shapes rather than either app's, on the operator's statement that the two share their
authoring logic. The second pass supports that on four shapes only, and on the *model* (a zone name
plus a wall clock, `VALUE=DATE` for all-day) rather than every spelling: the two clients wrote the
same three-day all-day event with different end properties (see the storage paragraph below). This
is a third method alongside the two at the top of the file: the resource's bytes as the server
stored them. Bytes need no second method to corroborate them, which is why one pass settles these
rows.

| Event kind | What the client wrote |
| --- | --- |
| Timed, all defaults | `DTSTART;TZID=Australia/Sydney:20260822T090000` + `DURATION:PT1H`, with a `VTIMEZONE` for the zone that Cyrus's JMAP→iCalendar converter added — the client's own JSCalendar carries no such component (see "How this server's writes render in the client" below) |
| Timed, zone chosen in the picker | `DTSTART;TZID=Asia/Hong_Kong:20260822T090000` + `DTEND;TZID=Asia/Hong_Kong:20260822T100000`, with a Cyrus-added `VTIMEZONE` carrying `TZID:Asia/Hong_Kong` |
| All-day, single day | `DTSTART;VALUE=DATE:20260822` + `DURATION:P1D`, plus `TRANSP:TRANSPARENT` |
| All-day, three days | `DTSTART;VALUE=DATE:20260822` + `DTEND;VALUE=DATE:20260825` — an **exclusive** end |
| Weekly timed series | `DTSTART;TZID=Australia/Sydney:20260822T090000` + `RRULE:FREQ=WEEKLY;COUNT=4` |
| Yearly all-day series | `DTSTART;VALUE=DATE:20260822` + `RRULE:FREQ=YEARLY;COUNT=3` + `DURATION:P1D` |
| Weekly timed series ended by a **date** ("Last occurs on") | `DTSTART;TZID=Australia/Sydney:20260826T093000` + `DURATION:PT1H` + `RRULE:FREQ=WEEKLY;UNTIL=20260923T135959Z`, with a Cyrus-added `VTIMEZONE` carrying `TZUNTIL:20260923T145959Z`. The `DTSTART` is the **post-edit** value; it was authored at `090000` and moved by the whole-series edit below |
| Monthly timed series, "every month on the 3rd Tuesday" | `DTSTART;TZID=Australia/Sydney:20260915T090000` + `DURATION:PT1H` + `RRULE:FREQ=MONTHLY;BYDAY=3TU;COUNT=3`, with a Cyrus-added `VTIMEZONE` carrying `TZUNTIL:20261116T230000Z` |
| All-day, three days, spanning the Sydney DST change | `DTSTART;VALUE=DATE:20261003` + `DURATION:P3D` + `TRANSP:TRANSPARENT` — no zone, no `VTIMEZONE` |
| All-day **daily series** across the same DST change | `DTSTART;VALUE=DATE:20261003` + `DURATION:P1D` + `RRULE:FREQ=DAILY;COUNT=3` + `TRANSP:TRANSPARENT` |

**On a timed series `UNTIL` is UTC, and it is the last second of the chosen local day.** The picker
was given a date, "Last occurs on Wed, 23 Sep 2026", and the client wrote `UNTIL=20260923T135959Z`,
23:59:59 on the 23rd in `Australia/Sydney`, converted to UTC. So among the values that *schedule* the
series, `UNTIL` is the one the client writes as a `Z` (the housekeeping timestamps are UTC too; see
"No event the client created here has a floating or absolute time" below), and the bound it means is
a whole local day rather than the series' own clock time. Note also what is **absent**: the weekly
rule carries no `BYDAY`, so the weekday is taken from `DTSTART` and a reader must not expect the rule
to restate it. The monthly "3rd Tuesday" rule does carry `BYDAY=3TU`, because there the weekday is
not derivable from `DTSTART` alone. Reading the series back, the client's own popup rendered the
`UNTIL` as a count plus a last date ("It occurs 5 times, starting on Wed, Aug 26, 2026 and last
occurring on Wed, Sep 23, 2026"), so a count in the UI is not evidence of a `COUNT` on the wire.

**A DST boundary leaves no trace in an all-day value.** Both October fixtures run across the Sydney
transition (DST starts 02:00 on Sun 4 Oct 2026) and neither records it: the single event is
`DTSTART;VALUE=DATE:20261003` + `DURATION:P3D`, the series is the same start + `DURATION:P1D` +
`RRULE:FREQ=DAILY;COUNT=3`, and neither carries a zone or an embedded `VTIMEZONE` at all. A
multi-day all-day event spanning a transition is a plain run of dates, which is what makes the
date-only reading in the window filter safe across one.

**No event the client created here has a floating or absolute time.** Every timed value in all six
is an IANA zone *name* plus a local wall clock. Not one `Z` form, not one numeric offset, not one
bare `DTSTART:20260822T090000`. The client writes a floating time in two cases, both measured later:
when "Floating time" is chosen in the zone picker (see ["Floating time"](#floating-time)), and on an
edited occurrence of a timed series switched to all day (see
["Editing a whole series"](#editing-a-whole-series)). The claim is about the values that *schedule*
an event — `DTSTART`, `DTEND`, `RECURRENCE-ID`, `EXDATE`, and a recurrence rule's own bound — and it
survives the second pass, where the only `Z` among them is the `UNTIL`. Read it as scoped to those
values, not to the resource: the housekeeping timestamps (`CREATED`, `DTSTAMP`, `LAST-MODIFIED`,
`TZUNTIL`) are UTC throughout. That is the measured ratification of the write model this server
ships (#139, #157): a zone name plus wall clock in both directions, and an omitted zone writing the
configured zone rather than leaving the value floating.

**All-day means `VALUE=DATE`, not a midnight-to-midnight timed span**, with that same edited
occurrence as the one exception. Both all-day shapes carry a date-only `DTSTART`, and the multi-day
one ends with a date-only `DTEND` one day past the last day it covers. So an all-day event is a run
of local days with no zone attached, and this is the measurement `list_calendar_events`' exact window
filter rests on (#162): a date-only value is the configured zone's local day, a date-only `DTEND` is
already exclusive so a `DTSTART..DTEND` span is read as the full multi-day local span with no day
added, and an all-day value is never converted to an instant. This server's create path already
serialises date-only input the same way.

**An all-day event is free by policy, and the editor is where that is measured.** Read off the
Fastmail client's event editor on 10 September 2026 (its pixels, not its bytes): the editor offers a
**busy/free control**, and its default follows the event's frame, **free** on an all-day event and
**busy** on a timed one. All three all-day rows in the table above carry `TRANSP:TRANSPARENT` (a
single day, a three-day span, a daily series), but three resources authored through one all-day UI
are equally consistent with that UI merely happening to set the property; a control whose default is
*keyed on the frame* makes it a deliberate policy. A new timed event has been seen stored as busy two
ways: **no timed row in the table above carries `TRANSP` at all**, while every timed series made on
2026-12-25 with that control left alone, and whose full record was kept, stores `TRANSP:OPAQUE` (see
"Authoring the rest of the repeat menu" below). What made them differ was not isolated. Both mean
busy, since RFC 5545 §3.8.2.7 reads an absent `TRANSP` as `OPAQUE`. This server's create path has the
same defaults ([#195](https://github.com/JonathanGodley/fastmail-mcp/issues/195)): by **default** a
date-only write emits `TRANSP:TRANSPARENT` and a timed write emits nothing.

Only `create_calendar_event`'s default rests on this measurement. `update_calendar_event` writes
`TRANSP` only when the caller asks (see "Free/busy crosses four tools" in `docs/conventions.md`), so
how the client spells busy, as `TRANSP:OPAQUE` or as no property at all, never has to be told apart
on the update path.

**Moving the busy/free control off its default** was measured on two kinds of event. On a timed
invitation this account received, Free stored `TRANSP:TRANSPARENT`, and back to Busy stored
`TRANSP:OPAQUE` (see "What each Edit setting writes" under ["Availability: what the client offers on
a received invitation"](#availability-what-the-client-offers-on-a-received-invitation)). On a timed
series of the account's own, changed for all its occurrences, they stored the same (see ["Editing a
whole series"](#editing-a-whole-series)). Still unmeasured: an all-day event set to busy, and a timed
event of the account's own that does not repeat set to free.

**Storage serialisation varies by path, within one account.** Among the six, some resources carry
`PRODID:-//Fastmail/2020.5/EN` and others `PRODID:-//CyrusIMAP.org/Cyrus …//EN`, and the end of an
event is spelled sometimes as `DURATION` and sometimes as `DTEND`. Both end-shapes are real on the
wire from the same account and from the same client, so neither can be treated as the canonical one;
a reader must handle both, and this server's parser does. An event can also have neither (see
["Lengths, and hours the clocks skip or repeat"](#lengths-and-hours-the-clocks-skip-or-repeat)). The
second pass sharpens it: the three-day all-day event authored on 23 August came back as
`DURATION:P3D` where the identically shaped one from 22 August had a date-only `DTEND`, so the two
spellings are not even split by event kind — the same kind of event, in one account, produced both.

### Authoring the rest of the repeat menu

**Method, for this section and every measurement below dated 2026-12-25.** Test series were authored
and edited in the **web** client on a temporary calendar, and the stored resources fetched back over
CalDAV with `scripts/probes/client-authored-events.probe.mjs`. Only the series under
["A series with guests"](#a-series-with-guests) had guests. † marks something observed that day of
which no stored read was kept, including a state before a change where only the state after it was
kept.

| Repeat choice | What the client wrote |
| --- | --- |
| Weekly on the start's own weekday, forever | `DTSTART;TZID=Australia/Sydney:20261225T090000` + `RRULE:FREQ=WEEKLY`: no `BYDAY`, no `UNTIL`, no `COUNT` |
| Weekly on Saturday and Sunday, forever | `DTSTART;TZID=Australia/Sydney:20270102T090000` + `RRULE:FREQ=WEEKLY;BYDAY=SA,SU` |
| Monthly on the 15th, three times | `DTSTART;TZID=Australia/Sydney:20270115T090000` + `RRULE:FREQ=MONTHLY;COUNT=3`: no `BYMONTHDAY`, so the day of the month comes from `DTSTART` |
| Daily, forever | `RRULE:FREQ=DAILY` † |
| All-day, weekly, last occurring on 7 February 2027 † | `DTSTART;VALUE=DATE:20270117` + `RRULE:FREQ=WEEKLY;UNTIL=20270207T000000Z` |

Every timed series in the table was made with the form's "1 hour" length and stores `DURATION:PT1H`.
Every one whose full record was kept stores `TRANSP:OPAQUE`, with the busy/free control at its
default †. The all-day one stores `DURATION:P1D` and `TRANSP:TRANSPARENT`.

**Monthly "on the last Monday" is stored `RRULE:FREQ=MONTHLY;BYDAY=-1MO`** (2026-12-28).

**An all-day series' `UNTIL` is the chosen date at `T000000Z`.**

**The `VTIMEZONE` is bounded only when the event ends.** Every timed record carries one definition,
shown zone by zone under ["The stored time zone definition"](#the-stored-time-zone-definition). A
forever series' definition has no `TZUNTIL`. Otherwise `TZUNTIL` is the end of the last
occurrence for a `COUNT` rule, `UNTIL` plus the event's length for an `UNTIL` rule, and the event's
own end once repeating is turned off. The all-day series carries no `VTIMEZONE`.

**A timed series holds its wall clock across a daylight-saving change.** A weekly 9:00 series from
28 March 2027 still showed at 9:00 in the app after Sydney's change on 4 April. Its stored keys after
the change agree: `EXDATE;TZID=Australia/Sydney:20270411T090000` and
`RECURRENCE-ID;TZID=Australia/Sydney:20270418T090000`.

### Lengths, and hours the clocks skip or repeat

Measured on 2026-12-25, on weekly series with no end. In 2027 Sydney's clocks go back on 4 April, and
New York's go forward on 14 March.

| Entered | Stored | Shown in the app † |
| --- | --- | --- |
| Tuesday 30 March 6:00 AM, with the end given as 8:30 AM † | `DURATION:PT2H30M` | |
| Saturday 3 April 11:00 PM for 5 hours, across Sydney's change | `DTSTART;TZID=Australia/Sydney:20270403T230000` + `DURATION:PT5H` | The first occurrence ends at 3:00 AM, the second at 4:00 AM |
| Sunday 14 March 2:30 AM in New York, a time skipped that day, for 1 hour | `DTSTART;TZID=America/New_York:20270314T023000` + `DURATION:PT1H` | "2:30 AM – 4:30 AM EDT", placed at 6:30 to 7:30 PM in Sydney, which is 3:30 to 4:30 AM in New York |
| Sunday 4 April 2:30 AM in Sydney, a time that comes twice that day, with the length left alone | `DTSTART;TZID=Australia/Sydney:20270404T023000`, with no `DURATION` and no `DTEND` | "2:30 AM AEDT", with no end |
| That last series, changed as a whole to end at 3:30 AM | `DURATION:PT2H` | 4 April "2:30 AM – 3:30 AM AEST (2 hours)", 11 April "2:30 AM – 4:30 AM AEST (2 hours)" |

- **A length is elapsed time**, stored as `DURATION` even when an end was entered. None of these
  records has a `DTEND`.
- **A skipped start is stored as entered**, not moved to a time that exists. A start at 2:30 AM on
  Sunday 3 October 2027, skipped in Sydney, was accepted too and shown as "2:30 AM – 4:30 AM AEDT
  (1 hour)" †; its stored form was not read.
- **A repeated start is the first of the two passes**: 2:30 to 3:30 AM that day is stored as two hours.
- **The app can make an event with no length.** On the repeated hour the form changed its own "1 hour"
  to "0 seconds (ends at 2:30 AM)" once the time was entered †, and saved that.
- **A length over a day stays in hours.** 9:00 AM on 2 March 2027 for 26 hours stored `DURATION:PT26H`,
  on a single event and on a weekly one alike.

### Floating time

Measured on 2026-12-25, with "Floating time" chosen in the zone picker.

| Event or change | What was stored |
| --- | --- |
| One event at 10:00 on 13 January 2027 | `DTSTART:20270113T100000`: no zone and no `Z` |
| Weekly, no end, at 10:00 from 12 January 2027 | `DTSTART:20270112T100000` + `DURATION:PT1H` + `RRULE:FREQ=WEEKLY` |
| That series' second occurrence moved to 10:30 | `RECURRENCE-ID:20270119T100000` with `DTSTART:20270119T103000` |
| Its third occurrence deleted | `EXDATE:20270126T100000` |
| Weekly at 10:00 from 1 February 2027, last occurring on 1 March | `RRULE:FREQ=WEEKLY;UNTIL=20270301T235959Z`: the end of the last day on the series' own clock, written with a `Z` |
| The first series, given the Sydney zone for all its occurrences | Every one of those values with `TZID=Australia/Sydney` at the same clock time |

None of the floating records carries a `VTIMEZONE`. The one given a zone gained Sydney's.

**A series can be switched to floating** (2026-12-28). A monthly series with
`RRULE:FREQ=MONTHLY;BYDAY=-1MO` and no edited or deleted occurrence, switched to "Floating time" with
"All occurrences", was stored with a start that has no `TZID`, the rule unchanged and
`X-JMAP-USEDEFAULTALERTS` still `TRUE`.

**A floating series can be made all-day** (2026-12-28). That rule on a floating series at 9:00 for an
hour, following the calendar's default reminders and with no edited or deleted occurrence, had "All day"
ticked with "All occurrences". `DTSTART:20120625T090000` became `DTSTART;VALUE=DATE:20120625`, the start's
own date, with `DURATION:P1D` and the rule unchanged. The form switched "Show as" to Free, stored as
`TRANSP:TRANSPARENT`. `X-JMAP-USEDEFAULTALERTS` was still `TRUE`, with the all-day default alarm in place
of the timed one, and `SEQUENCE` went up by one.

**With edited occurrences** (2026-12-28), on one daily series at 9:00 for an hour from 5 March 2012, on the
calendar's default reminders, changed three times in turn:

| Change | What was stored |
| --- | --- |
| "Floating time", "All occurrences", from a Sydney zone | The series' start and every edited occurrence's `DTSTART` and `RECURRENCE-ID` with no `TZID`; the rule unchanged |
| "All day", "This and all future occurrences" from 27 June | A new record: `DTSTART;VALUE=DATE:20120627`, `DURATION:P1D`, `RRULE:FREQ=DAILY`, `TRANSP:TRANSPARENT`, on the all-day default reminders. The original stayed floating and timed, with `RRULE:FREQ=DAILY;UNTIL=20120626T090000Z`: the start of the last occurrence it keeps, on the series' own clock, with a `Z`. The app described it as occurring 114 times |
| "All day", "All occurrences", on that original | `DTSTART;VALUE=DATE:20120305`, `DURATION:P1D`, `TRANSP:TRANSPARENT`, `RRULE:FREQ=DAILY;UNTIL=20120626T000000Z`, on the all-day default reminders |

Each of the two all-day changes raised `SEQUENCE` by one on every block of the record changed. In the last
of them:

- An occurrence edited in its title alone became `DTSTART;VALUE=DATE:20120310` under
  `RECURRENCE-ID;VALUE=DATE:20120310`, with `P1D`, free, and the all-day default alarm.
- One moved to another time, or to another day at the same time, kept its own start as a floating time:
  `DTSTART:20120306T140000` under `RECURRENCE-ID;VALUE=DATE:20120307`, with `P1D` and free. Its flag was
  `TRUE`, and its alarm was still the timed default. The four stored so had
  `SHOW-WITHOUT-TIME;VALUE=BOOLEAN:TRUE`, and no other block had it.
- Two edited occurrences that shared the start `20120306T140000` still did. The server's expansion listed
  such a one with `DTSTART:20120306T140000Z` and `DURATION:PT86400S`.

### Taking the time zone off an event

Measured from 2026-12-28 to 2026-12-31 on invented events, one run each, on an account in Sydney
([#328](https://github.com/JonathanGodley/fastmail-mcp/issues/328)). "Floating time" was picked and the
clock left as the form showed it, except where a row says otherwise.

**A single event** took a start and an end with no zone:

| Stored before | After |
| --- | --- |
| One zone | the same clocks; `SEQUENCE` up by one, with guests and without |
| All-day, "All day" unticked in the same save | 9:00 for one hour, which the form filled in |
| A start and an end in two zones, both set to floating | each at its own clock, so the length is the gap between the two clocks |
| The same, the start alone set to floating | the app said it saved, and nothing was stored (twice) |
| UTC | the clock the form showed, which is the account's |
| One zone, 19:00 to 11:00 the next day, made to repeat in the same save | the same clocks and a weekly rule; picking floating for the start set the end too |
| A series, its repeat switched off in the same save | one event at the same clock |

**A whole series** ("All occurrences") had `SEQUENCE` go up by one on every block. Its start, its deleted
dates and the `RECURRENCE-ID` of every edited occurrence became clocks with no zone, moved with the
series. The form showed a series stored in UTC on UTC's clock, and that is the clock it kept. An edited
occurrence's own start:

| Series, and the change with it | Edited occurrence before | After |
| --- | --- | --- |
| Brisbane, nothing else | at a clock of its own in Brisbane | the same clock, no zone |
| The same | in Tokyo, at another clock | unchanged |
| 13:00 Sydney, nothing else | 11:00 Tokyo | unchanged |
| The same | 13:00, no zone | unchanged |
| The same | UTC, at the series' own moment, its digits or another time | unchanged |
| The same | all-day | unchanged |
| 11:30 Sydney, clock to 13:00 | 14:00 Sydney | 14:00, no zone |
| The same | 11:30 Tokyo | 13:00 Tokyo |
| 11:30 Sydney, to the next date | 14:00 Sydney | 14:00 on its own date, no zone |
| The same | 11:30 Tokyo | 11:30 Tokyo on the next date |
| 13:00 Sydney, clock to 15:00 | 13:00, no zone | 15:00, no zone |
| The same | 12:00 Tokyo, the series' own moment | unchanged |
| Stored in UTC, nothing else | `T040000Z` | 4:00, no zone |
| The same | no zone | unchanged |
| 13:00 in a zone only the record defines, at +05:00 | at a clock of its own there | the same clock, no zone |
| All-day, to 9:00 for one hour | all-day on its own date | 9:00 that date, one hour |
| The same | all-day, moved to another date | midnight on that date, one hour |
| The same | edited earlier to have a clock | its date and clock, one hour |
| The same | 10:00 to 11:00 Sydney | unchanged |

A rule the form cannot show (`BYMONTHDAY=1,3`) and one that sets hours (`BYHOUR=13,16`) were kept as
stored. With the clock moved too, the second listed other occurrences than before. An occurrence that starts
in the series' zone and ends in Tokyo stopped the switch: the app said it saved, and stored nothing. In
one of the two all-day runs an edited occurrence that differed from the series in nothing was no longer
stored afterwards.

The switch was saved where it put an edited occurrence on the moment of one of the series' own
(2027-01-02, one run). A series at 13:00 in Sydney from 1 February 2017, with
`RRULE:FREQ=MONTHLY;BYMONTHDAY=1,3;COUNT=6`, held one edited occurrence, that of 3 February, starting at
`20170301T130000Z`. Afterwards the series' start and that `RECURRENCE-ID` had no zone, the rule and the
edited start were unchanged, and `SEQUENCE` was up by one on both blocks. The app's month view showed
both in March, as before the save: the series' own at 13:00 on the 1st and the edited one at midnight on
the 2nd. April was not looked at. The calendar server places
a clock with no zone as UTC, and its expansion gave five: at `20170301T130000Z` the edited one alone.
`list_calendar_events` listed those five.

The end of the rule:

| Change | `UNTIL` |
| --- | --- |
| Clock and date as they were | its clock in the series' old zone, written with a `Z`: `T125959Z` on a Sydney series became `T235959Z`, and the end of a New York series that ended on a date became `T235959Z` too |
| Clock or date moved | the last second of its own date, with a `Z` |
| All-day made timed | `T235959Z` on its date |

**"This and all future occurrences"** stored a new record with no zone and the rule, and ended the
original as [any cut](#this-and-all-future-occurrences) does. Guests were kept on both. In a 13:00 Sydney series
with an end, the later occurrence at 15:00 Sydney became 15:00 with no zone, the one at 13:00 Tokyo was
unchanged, and the end kept its clock as above. The new record had `SEQUENCE` 0, and the original's went up by one.

**"This event only"** stored that occurrence's start at the clock it had with no zone, and left its
`RECURRENCE-ID` and the series as they were: in a Sydney series, for 12:00 in New York in a floating
series at 15:00, and in a series stored in UTC, whose form showed UTC's clock. An occurrence stored at
`T030000Z` in a 15:00 Sydney series, whose form showed 3:00 in UTC, became 3:00 to 4:00 with no zone; that
record already held edited occurrences, and `SEQUENCE` went up by one on every block. Saved beside another
occurrence in a zone only the record defines, at +05:00, it rewrote that one's zone to `Etc/GMT-5` at the
same clock. "All day" is disabled for one occurrence, of a timed series and of an all-day one.

**Guests' answers** were reset on a single event and on a whole series, and on that block alone for "This
event only".

Not measured: an event whose clocks, kept as they are, end at or before they start; an occurrence that
starts in another zone than the series and ends in a third; an all-day series that holds an occurrence with
a time in a zone, made timed in a named zone.

### One occurrence on floating time

Measured on 2026-12-29, on weekly series at 13:00 in Sydney, one occurrence of each given "Floating
time" with "This event only" ([#337](https://github.com/JonathanGodley/fastmail-mcp/issues/337)). It was
stored with a start that has no zone, under a name that has one: `DTSTART:20121010T130000` and
`RECURRENCE-ID;TZID=Australia/Sydney:20121010T130000`.

| The occurrence's own clock | What the server's expansion holds for that date |
| --- | --- |
| 13:00, the one the series gave it (two records) | Two blocks, both `RECURRENCE-ID:20121010T020000Z`: one with `DTSTART:20121010T020000Z` and the series' own properties, and one with `DTSTART:20121010T130000Z` and the edited block's |
| 15:00 (one record) | One block, the edited one: `DTSTART:20121010T150000Z` and `RECURRENCE-ID:20121010T020000Z` |
| 13:00, once the whole series was floating too | One block for each date |

Measured on 2026-12-29 too, on an invented weekly series at 13:00 in Sydney: the occurrence of the 21st
was set to floating 13:00, then that of the 28th was moved to midnight in Sydney at the start of the
22nd, which is 13:00 UTC on the 21st. The record held the floating block before the moved one. The
expansion held the series' own block at the 21st's original moment, one block at 13:00 UTC on the 21st
under the 28th's name, and none for the floating one. The other stored order is not measured.

Measured on 2026-12-31, the other way round: occurrences of series on floating time, each given a time
zone with "This event only" ([#343](https://github.com/JonathanGodley/fastmail-mcp/issues/343)). Each was
stored with a start that has a zone, under a name that has none. In the table `D` is the occurrence's
date and `D-1` the day before.

| The series, and the occurrence's own clock | What the server's expansion holds for that date |
| --- | --- |
| Daily at 9:00; 9:00 in `Australia/Sydney` | Two blocks, both `RECURRENCE-ID:DT090000Z`: the edited one with `DTSTART:D-1T230000Z`, and the series' own with `DTSTART:DT090000Z` |
| Daily at 9:00; 9:00 in `America/New_York` | Two blocks, both `RECURRENCE-ID:DT090000Z`: the series' own with `DTSTART:DT090000Z`, and the edited one with `DTSTART:DT130000Z` |
| Weekly at 13:00; 11:00 in `Asia/Tokyo` | One block, the edited one |

A range that held the series' own moment and not the edited block's returned the series' own block alone:
for the Sydney one, a range that began at 00:00 UTC on `D`; for the New York one (one run), a range from
08:00 to 11:00 UTC on `D`. A range that held the edited block's moment and not the series' own returned
the edited block alone (one run each): for the Sydney one, a range from 22:00 UTC on `D-1` to 00:00 UTC
on `D`; for the New York one, a range from 12:00 to 14:00 UTC on `D`. The web app showed one event for
each, at its real moment, and nothing at the series' clock.

**Derived, not measured.** In the Cyrus source an edited occurrence empties the moment it was made from
only where its start differs from its name, and where either has no zone the two are compared by their
digits alone. So the series' own block stays exactly where the digits are the same. By that reading a
first occurrence's has no `RECURRENCE-ID`, and an occurrence of a floating series stored in UTC with the
series' digits leaves none, being at the series' own moment.

### An occurrence named with no time zone

Measured on 2026-12-31 and 2027-01-01, one run each, on invented records of a kind the web app does not write
([#343](https://github.com/JonathanGodley/fastmail-mcp/issues/343)): a daily series from 13:00 to 14:00 in
`Australia/Sydney`, the account's own zone, with one edited occurrence stored with
`RECURRENCE-ID:20130206T130000` and `DTSTART;TZID=Australia/Sydney:20130206T150000`.

- **The server's expansion** for that day held two blocks: the series' own, with `DTSTART:20130206T020000Z` and
  `RECURRENCE-ID:20130206T020000Z`, and the edited one, with `DTSTART:20130206T040000Z` and
  `RECURRENCE-ID:20130206T130000Z`, its name's digits as UTC.
- **The web app** showed one event that day, at 15:00, as the series' 13:00 occurrence.
- **"This event only"**, its start changed there from 15:00 to 17:00, stored it from 17:00 to 18:00 in Sydney
  under `RECURRENCE-ID;TZID=Australia/Sydney:20130206T130000`, and raised `SEQUENCE` from 0 to 1 on both
  blocks. The expansion then held ten blocks, one for each day.
- **"This event only" on another occurrence**, in a second record of the same kind with its edited occurrence
  named `RECURRENCE-ID:20130403T130000`: a new title for the one on 2 April added an edited block for that day
  and rewrote the 3 April one's name to `RECURRENCE-ID;TZID=Australia/Sydney:20130403T130000`, its start and
  end unchanged. `SEQUENCE` stayed 0 on every block.

Four more records of that shape, each ten days from 13:00 to 14:00 with the third day's occurrence at 15:00
under a name with no zone, every block titled alike and at `SEQUENCE:0`, were each changed on 2027-01-01. This is what
the first change to each left; two were [split later that day](#this-and-all-future-occurrences):

- **Delete, "This event only"**, on the occurrence so named, 8 May 2013, left one block: the series, with
  `EXDATE;TZID=Australia/Sydney:20130508T130000` and `SEQUENCE:1`. The expansion then held nine blocks.
- **"All occurrences"**, a new title, opened from the 4 June occurrence: both blocks had the title and
  `SEQUENCE:1`, and the edited one, still at 15:00, was named
  `RECURRENCE-ID;TZID=Australia/Sydney:20130605T130000`. The expansion held ten blocks.
- **"This and all future occurrences"**, a new title from 2 July, the day before the one so named. The original
  was left with one block, from 1 July, under its old title, with `RRULE:FREQ=DAILY;UNTIL=20130701T030000Z` and
  `SEQUENCE:1`. A new record had the new title on two blocks, both at `SEQUENCE:0`: the series from 13:00 on
  2 July, with `RRULE:FREQ=DAILY;UNTIL=20130710T030000Z`, and the edited one, still at 15:00, named
  `RECURRENCE-ID;TZID=Australia/Sydney:20130703T130000`. Both records had a `RELATED-TO`. The seeded rule was
  `FREQ=DAILY;COUNT=10`; that both ended on dates is
  [not due to the name](#this-and-all-future-occurrences).
- **"This event only" with a guest**, whose invented address is on both blocks: a new title for 3 September, the
  day before the one so named, added a block for that day named in the zone, and renamed the other
  `RECURRENCE-ID;TZID=Australia/Sydney:20130904T130000`, its title and 15:00 start unchanged. `SEQUENCE` stayed 0
  on all three. A mail search some minutes later found no message; the occurrences had ended in 2013.

Not measured: a delete of another occurrence, of the whole series or from one occurrence on; new times for the
whole series, for another occurrence, or from one occurrence on; a split at the occurrence so named; a name
whose digits are not the series' clock, are on a date the series excludes, or are a clock that is skipped that day; a
series in UTC, or in another zone than the account's; mail to guests of occurrences still to come; an occurrence named so that itself
starts in another zone, in UTC, on floating time or on a date.

### The stored time zone definition

Measured on 2026-12-25: a weekly event with no end, starting at 9:00 on 11 January 2027, was made in
each zone below, except that Sydney's block is from one of five occurrences. The blocks are as stored.
Every other record read with these had the same definition for its zone but for `TZUNTIL` and, for Hong
Kong, the `DTSTART` of its one part.

`America/New_York`:

```
BEGIN:VTIMEZONE
TZID:America/New_York
LAST-MODIFIED:20261217T181449Z
X-LIC-LOCATION:America/New_York
BEGIN:DAYLIGHT
TZNAME:EDT
TZOFFSETFROM:-0500
TZOFFSETTO:-0400
DTSTART:20070311T020000
RRULE:FREQ=YEARLY;BYMONTH=3;BYDAY=2SU
END:DAYLIGHT
BEGIN:STANDARD
TZNAME:EST
TZOFFSETFROM:-0400
TZOFFSETTO:-0500
DTSTART:20071104T020000
RRULE:FREQ=YEARLY;BYMONTH=11;BYDAY=1SU
END:STANDARD
END:VTIMEZONE
```

`Europe/London`:

```
BEGIN:VTIMEZONE
TZID:Europe/London
LAST-MODIFIED:20261217T181449Z
X-LIC-LOCATION:Europe/London
BEGIN:DAYLIGHT
TZNAME:BST
TZOFFSETFROM:+0000
TZOFFSETTO:+0100
DTSTART:19810329T010000
RRULE:FREQ=YEARLY;BYMONTH=3;BYDAY=-1SU
END:DAYLIGHT
BEGIN:STANDARD
TZNAME:GMT
TZOFFSETFROM:+0100
TZOFFSETTO:+0000
DTSTART:19961027T020000
RRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=-1SU
END:STANDARD
END:VTIMEZONE
```

`Asia/Hong_Kong`:

```
BEGIN:VTIMEZONE
TZID:Asia/Hong_Kong
LAST-MODIFIED:20261217T181449Z
X-LIC-LOCATION:Asia/Hong_Kong
BEGIN:STANDARD
TZNAME:HKT
TZOFFSETFROM:+0800
TZOFFSETTO:+0800
DTSTART:20270111T090000
END:STANDARD
END:VTIMEZONE
```

`America/Santiago`:

```
BEGIN:VTIMEZONE
TZID:America/Santiago
LAST-MODIFIED:20261217T181449Z
X-LIC-LOCATION:America/Santiago
BEGIN:STANDARD
TZNAME:%z
TZOFFSETFROM:-0300
TZOFFSETTO:-0400
DTSTART:20190407T000000
RRULE:FREQ=YEARLY;BYMONTH=4;BYMONTHDAY=2,3,4,5,6,7,8;BYDAY=SU
END:STANDARD
BEGIN:DAYLIGHT
TZNAME:%z
TZOFFSETFROM:-0400
TZOFFSETTO:-0300
DTSTART:20230903T000000
RRULE:FREQ=YEARLY;BYMONTH=9;BYMONTHDAY=2,3,4,5,6,7,8;BYDAY=SU
END:DAYLIGHT
END:VTIMEZONE
```

`Asia/Jerusalem`:

```
BEGIN:VTIMEZONE
TZID:Asia/Jerusalem
LAST-MODIFIED:20261217T181449Z
X-LIC-LOCATION:Asia/Jerusalem
BEGIN:DAYLIGHT
TZNAME:IDT
TZOFFSETFROM:+0200
TZOFFSETTO:+0300
DTSTART:20130329T020000
RRULE:FREQ=YEARLY;BYMONTH=3;BYMONTHDAY=23,24,25,26,27,28,29;BYDAY=FR
END:DAYLIGHT
BEGIN:STANDARD
TZNAME:IST
TZOFFSETFROM:+0300
TZOFFSETTO:+0200
DTSTART:20131027T020000
RRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=-1SU
END:STANDARD
END:VTIMEZONE
```

`Africa/Cairo`:

```
BEGIN:VTIMEZONE
TZID:Africa/Cairo
LAST-MODIFIED:20261217T181449Z
X-LIC-LOCATION:Africa/Cairo
BEGIN:DAYLIGHT
TZNAME:EEST
TZOFFSETFROM:+0200
TZOFFSETTO:+0300
DTSTART:20230428T000000
RRULE:FREQ=YEARLY;BYMONTH=4;BYDAY=-1FR
END:DAYLIGHT
BEGIN:STANDARD
TZNAME:EET
TZOFFSETFROM:+0300
TZOFFSETTO:+0200
DTSTART:20231027T000000
RRULE:FREQ=YEARLY;BYYEARDAY=-61,-62,-63,-64,-65,-66,-67;BYDAY=FR
END:STANDARD
END:VTIMEZONE
```

`America/Nuuk`:

```
BEGIN:VTIMEZONE
TZID:America/Nuuk
LAST-MODIFIED:20261217T181449Z
X-LIC-LOCATION:America/Nuuk
BEGIN:DAYLIGHT
TZNAME:%z
TZOFFSETFROM:-0200
TZOFFSETTO:-0100
DTSTART:20240330T230000
RRULE:FREQ=YEARLY;BYMONTH=3;BYMONTHDAY=24,25,26,27,28,29,30;BYDAY=SA
END:DAYLIGHT
BEGIN:STANDARD
TZNAME:%z
TZOFFSETFROM:-0100
TZOFFSETTO:-0200
DTSTART:20241027T000000
RRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=-1SU
END:STANDARD
END:VTIMEZONE
```

`Australia/Sydney`, five times:

```
BEGIN:VTIMEZONE
TZID:Australia/Sydney
LAST-MODIFIED:20261217T181449Z
X-LIC-LOCATION:Australia/Sydney
TZUNTIL:20270207T230000Z
BEGIN:STANDARD
TZNAME:AEST
TZOFFSETFROM:+1100
TZOFFSETTO:+1000
DTSTART:20080406T030000
RRULE:FREQ=YEARLY;BYMONTH=4;BYDAY=1SU
END:STANDARD
BEGIN:DAYLIGHT
TZNAME:AEDT
TZOFFSETFROM:+1000
TZOFFSETTO:+1100
DTSTART:20081005T020000
RRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=1SU
END:DAYLIGHT
END:VTIMEZONE
```

- **Seven of the eight have a `STANDARD` and a `DAYLIGHT` part, each with a yearly `RRULE` that has no
  end**, the part with the earlier `DTSTART` first.
- **Hong Kong's has one `STANDARD` part and no `RRULE`**, and that part's `DTSTART` is the series' own
  start. It was so on both Hong Kong series read, with different starts.
- **`TZNAME` is the literal text `%z`** for Santiago and Nuuk.
- **`TZUNTIL` follows `X-LIC-LOCATION`** when the event ends:

  | Event | `TZUNTIL` | Which is |
  | --- | --- | --- |
  | Sydney, `RRULE:FREQ=WEEKLY;COUNT=5` | `20270207T230000Z` | the end of the fifth occurrence |
  | Sydney, not repeating | `20270110T230000Z` | the event's end |
  | New York, `RRULE:FREQ=WEEKLY;UNTIL=20270302T045959Z` | `20270302T055959Z` | `UNTIL` plus the hour the event lasts |

### Editing one occurrence of a series

The weekly series was edited twice in the client: the third occurrence deleted, the second moved
half an hour later. Both edits landed in **one resource under one UID**, as two VEVENT blocks.

- The deleted occurrence became `EXDATE;TZID=Australia/Sydney:20260905T090000` on the master — an
  exclusion date, **not** a `STATUS:CANCELLED` override block.
- The moved occurrence became a sibling override VEVENT:
  `RECURRENCE-ID;TZID=Australia/Sydney:20260829T090000` with
  `DTSTART;TZID=Australia/Sydney:20260829T093000`.
- `SEQUENCE` was bumped to 1 on both blocks.

Note that the `RECURRENCE-ID` carries the same zone-name-plus-wall-clock form as everything else,
so identifying an occurrence uses the same model as scheduling one.

Measured on 2026-12-25, with "This event only":

- An edited occurrence's block is a whole event: its own `DTSTART`, `DURATION`, `SUMMARY`, `TRANSP`
  and `VALARM`, without the `RRULE` or the `EXDATE`s. An occurrence whose title alone was changed
  has a `DTSTART` equal to its `RECURRENCE-ID`.
- Deleting an occurrence that had been edited removes its block and adds an `EXDATE` at its
  **original** start: the block with `RECURRENCE-ID;TZID=Australia/Sydney:20270211T090000` and a
  9:30 start became `EXDATE;TZID=Australia/Sydney:20270211T090000`.
- **So does deleting an edited *last* occurrence**, which ends no series (measured 2026-12-26). On a
  weekly series of four at 9:00 from 7 January 2027, the fourth, 28 January, was moved to 14:00 on
  its own and then deleted. The rule still said `COUNT=4`, the exclusion was at 28 January 9:00, the
  edited block was gone, `SEQUENCE` went up by one and the stamps moved. On a series' last occurrence
  the app's menus offer only "This event only" and "All occurrences" †.
- Deleting the **first** occurrence adds an `EXDATE` equal to the series' `DTSTART`, value and form,
  and changes neither `DTSTART` nor the rule. Read back on a daily series made to occur five times
  (the probe's `app` phase, below): `RRULE:FREQ=DAILY;COUNT=5` still, with one `TZID` exclusion at
  the start, and the server listed days 1 to 4 counted from it. **The app's popup says otherwise**:
  it describes that series as starting on the second day, with four occurrences. †
- **The only occurrence left is shown, and deleted, as an event that does not repeat** (2026-12-28). On a
  daily series set to occur twice, Delete on the first occurrence offered "This event only" and "All
  occurrences"; "This event only" stored an `EXDATE` for it and left the rule unchanged. The app showed
  the one left with no line about repeating, and its Delete had no menu: one click removed the whole
  record. A series made to occur once, stored as `RRULE:FREQ=DAILY;COUNT=1`, was shown and deleted the
  same way.
- **An occurrence can be moved onto another's start**, and the app gives no warning †. On a daily
  series at 14:00, the second occurrence moved a day later became `RECURRENCE-ID` `20270309T140000`
  with `DTSTART` `20270310T140000`; on another, the third moved a day earlier became `RECURRENCE-ID`
  `20270317T140000` with `DTSTART` `20270316T140000`. Neither gained an `EXDATE`. Both times the app
  shows two events side by side on the shared day and none on the day left †.
- **One occurrence's own reminder takes that occurrence alone off the default reminders.** On two
  series that followed the calendar's defaults, one occurrence was set to 2 hours before. Its block
  then had no `X-JMAP-USEDEFAULTALERTS` line and one alarm, `TRIGGER;RELATED=START:-PT2H` with
  `DESCRIPTION:Reminder`. The series block, and on one of the two another edited occurrence, kept the
  flag `TRUE` and the default alarm. A CalDAV write of the same change does more, unless a request
  header stops it: see ["One occurrence's reminder and the default
  reminders"](#one-occurrences-reminder-and-the-default-reminders).
- The form for one occurrence shows All day and Calendar greyed out, and has no repeat section. †

### Editing a whole series

The weekly `UNTIL` series was edited from its **first** occurrence, choosing **All occurrences**,
with the title changed and the start moved from 9:00 to 9:30. The client rewrote the **master VEVENT
in place**, and wrote nothing else:

Only the **post-edit** bytes were fetched, so the two-sided claims below are marked with what they
rest on. Read an unmarked one as measured.

- `DTSTART` is `20260826T093000` and the `SUMMARY` is the new title, in the one existing block.
  The `090000` and the old title it moved *from* are the operator's own authoring and edit actions
  — 9:00 was entered in the picker and 9:30 typed over it, and the title was retyped — not a
  pre-edit fetch. The table row above records the same post-edit value.
- `SEQUENCE` is **1**, and `DTSTAMP` and `LAST-MODIFIED` are later than the resource's `CREATED`.
  That it was 0 before is *inferred* from the three sibling resources authored in the same pass and
  not edited, which all carry `SEQUENCE:0`.
- **One resource, one UID, after the edit** — the edit did not fork the series into a second
  resource. This is not a before-and-after comparison of the UID: only the post-edit resource was
  read, so what is measured is that a single resource under a single UID is what the series is.
  It is bounded, though, by how that resource was found: a title-substring sweep across **every
  calendar collection in the account** over 2026-07-24 to 2026-12-21 returned exactly four
  resources for the pass's four events. A fork would have had to land outside that window or under
  a title not containing the substring to escape it.
- `RRULE` carries `UNTIL=20260923T135959Z`, exactly as authored, so moving the series did not move
  its end bound with it. That the rule is otherwise unchanged is *inferred* from the client's own
  popup, which read the same before and after the edit — "5 times … last occurring on Wed, Sep 23".
- **No override VEVENT, no `RECURRENCE-ID`, no `EXDATE`.** The resource still holds exactly one
  VEVENT. It also carries **no `DESCRIPTION`** at all; the three un-edited siblings each carry an
  empty `DESCRIPTION:`, so the rewrite most likely dropped one — *inferred* from the siblings, not
  from a pre-edit fetch. Noise either way, but it suggests the block is rewritten rather than
  patched. After the whole-series edits of 2026-12-25, every series made with no description, and
  whose full record was kept, still had its empty `DESCRIPTION:`.

On this series, which had no edited or deleted occurrence, nothing structural distinguishes the
whole-series edit from an event that was never edited: only `SEQUENCE` and the timestamps record that
anything happened.

**On a series with edited or deleted occurrences**, "All occurrences" was measured on 2026-12-25. The
form shows the series' first start, whichever occurrence it was opened from, and lists the deleted
occurrences under "The event does not occur on:", each with an x †.

| Whole-series change | What was stored |
| --- | --- |
| Title | The new title on the series block, and on an edited occurrence whose title had equalled the series' old one. An edited occurrence with its own title kept it |
| Location | The new `LOCATION` on the series block, and on an edited occurrence that had none † or had the series' old one, though it had its own title. An edited occurrence with its own location kept it |
| Description | The new `DESCRIPTION` on the series block, and on an edited occurrence that had the series' old one. An edited occurrence with its own kept it |
| Length, 1 hour to 2 | `DURATION:PT2H` on the series block and on both edited occurrences, whose length had equalled the series' |
| Busy to free | `TRANSP:TRANSPARENT` on the series block and on edited occurrences that were busy |
| Free to busy | `TRANSP:OPAQUE` on the series block and on both edited occurrences, one of which had been set free by itself before the series was |
| Reminder, the defaults to 1 day before | One alarm, `TRIGGER;RELATED=START:-P1D`, and no `X-JMAP-USEDEFAULTALERTS` line, on the series block and on an edited occurrence that followed the defaults. An edited occurrence with its own reminder kept it |
| Time, 9:00 to 11:00 | `DTSTART`, each `EXDATE` and each `RECURRENCE-ID` moved to `T110000`. An edited occurrence still at the series' time moved to 11:00 with it †; one with its own 9:30 start kept it |
| First date, a Thursday to the next day † | `DTSTART`, each `EXDATE` and each `RECURRENCE-ID` moved one day later. `RRULE:FREQ=WEEKLY` was unchanged, so the series now falls on Fridays. The edited occurrence kept its own `DTSTART`, `20270121T093000`, under `RECURRENCE-ID;TZID=Australia/Sydney:20270122T090000` |
| Rule, every week to every other week | `RRULE:FREQ=WEEKLY;INTERVAL=2`. `EXDATE`s and edited occurrences stayed as stored, including those on dates the new rule drops; the app still showed such an edited occurrence |
| Repeat turned off | One event at the series' first start, with no `RRULE`, no `EXDATE` and no edited occurrence |

**An edited occurrence's own free/busy lasted only until the series matched it.** The occurrence set
free by itself, above, stayed free while the series was made free, and then became busy with it. The
rows above fit one reading: an edited occurrence takes a change to a field when its value equals the
series' at that moment. That a value once its own is lost this way was seen for free/busy only, and the
default alarm on a switch to all day does not fit the reading: an edited occurrence kept the one it had
shared with the series (see the floating occurrence, below).

**An edited occurrence on a day the zone skipped went with the series while it was still on that day,
and kept its start once it had been moved to the next.** Measured in the app on 2026-12-28, on a series
weekly on Fridays at 09:00 in `Pacific/Apia` from 23 December 2011; Samoa skipped 30 December. The
changes were made in this order, the first and third with "This event only", and the edited
occurrence's title and reminder did not change after the first:

| Change | Series `DTSTART` | Edited `DTSTART` | Edited `RECURRENCE-ID` |
| --- | --- | --- | --- |
| The 30 December occurrence retitled | `20111223T090000` | `20111230T090000` | `20111230T090000` |
| Whole series an hour later | `20111223T100000` | `20111230T100000` | `20111230T100000` |
| That occurrence moved to 31 December, 10:00 | `20111223T100000` | `20111231T100000` | `20111230T100000` |
| Whole series an hour later | `20111223T110000` | `20111231T100000` | `20111230T110000` |

The server's expansion listed the edited occurrence at `20111230T190000Z` after the first change. After
the last it gave `DTSTART:20111230T200000Z` and `RECURRENCE-ID:20111230T210000Z`.

A move of the whole series to the day before did the same, measured in the app on the same day. The
start date of that series, then at 11:00, was changed from 23 to 22 December, which stored
`20111222T110000` and left the rule `FREQ=WEEKLY`. `SEQUENCE` went up by one on both blocks.

| Edited occurrence | `DTSTART` before | `DTSTART` after | `RECURRENCE-ID` before | `RECURRENCE-ID` after |
| --- | --- | --- | --- | --- |
| Still at its own start, with its own title | `20111230T110000` | `20111229T110000` | `20111230T110000` | `20111229T110000` |
| At a time of its own | `20111231T100000` | `20111231T100000` | `20111230T110000` | `20111229T110000` |

The app's form accepts the skipped day for one occurrence: "30 Dec 2011, 11:00 AM", in Samoa time, was
stored as `20111230T110000`.

**Turning repeat off left the series' own first occurrence in every case tried.** Three weekly series
from 11 January 2027 were each changed this way, with no warning †:

| Before | After |
| --- | --- |
| First occurrence deleted: `EXDATE` equal to `DTSTART` | The single event is that deleted occurrence, back again |
| First occurrence edited: its own title, and 12:30 where the series had 12:00 | The single event has the series' title and 12:00; the edit is gone |
| Second occurrence retitled, third deleted | The single event has the series' title and start |

**A whole-series change of date moves the exclusions and the `RECURRENCE-ID`s by as many days as the
start**, and leaves an edited occurrence that has its own start where it was. Each series below had one
occurrence deleted and one retitled and moved half an hour later; the start was moved two days later.

| Series | `RRULE` before | `RRULE` after | `EXDATE` | `RECURRENCE-ID` |
| --- | --- | --- | --- | --- |
| "on Saturday & Sunday", from Saturday 23 January 2027 | `FREQ=WEEKLY;BYDAY=SA,SU` | `FREQ=WEEKLY;BYDAY=MO,WE,FR` | 30 January to 1 February | 7 to 9 February |
| Daily, ten times | `FREQ=DAILY;COUNT=10` | the same | 23 to 25 February | 1 to 3 March |
| Weekly, from Monday 1 March to 29 March | `FREQ=WEEKLY;UNTIL=20270329T125959Z` | the same | 15 to 17 March | 22 to 24 March |
| Weekly, six times | `FREQ=WEEKLY;COUNT=6` | the same | 15 to 17 March | 22 to 24 March |
| Monthly on the 1st | `FREQ=MONTHLY` | the same | 1 to 3 March | 1 to 3 April |
| Monthly on the 2nd Tuesday | `FREQ=MONTHLY;BYDAY=2TU` | `FREQ=MONTHLY;BYDAY=2TH` | 9 to 11 February | 9 to 11 March |
| Yearly | `FREQ=YEARLY` | the same | 22 to 24 February 2028 | 22 to 24 February 2029 |

- **The new `RECURRENCE-ID` need not be a date the rule gives.** In the first row it is Tuesday
  9 February, under a rule of Mondays, Wednesdays and Fridays.
- **A kept `UNTIL` can lose an occurrence.** Moved to Wednesdays, the third series' rule gives four
  dates by 29 March where it had given five.
- **Typing a date can tick a further weekday**, because the form acts on a half-typed date †. The moves
  in the rest of this list were made with its date picker.
- **A move to an earlier date does the same.** A weekly 15:00 series moved from 3 March 2027 to 1 March
  had its `EXDATE` go from 10 to 8 March and a `RECURRENCE-ID` from 17 to 15 March. That occurrence's
  own start, 15:30 on 17 March, stayed.
- **So does an all-day series.** Moved from 1 to 3 February 2027, its `EXDATE` and `RECURRENCE-ID`
  moved two days, `UNTIL=20270329T000000Z` was kept, and the edited occurrence kept its own date.
- **An edited occurrence with only its own title moves with the series**, its `DTSTART` too: from 9 to
  11 February 2027.
- **A series can be moved past its own end**, with no warning †. One ending on 1 March 2027 and
  moved to 8 March stored `DTSTART;TZID=Australia/Sydney:20270308T120000` beside the old
  `UNTIL=20270301T125959Z`. The form then said "Occurs once", and the app showed it on 8 March †.
  What the server's own expansion makes of such a rule is
  [below](#a-rule-that-ends-before-the-series-starts).

**A move can change which weekdays a weekly series repeats on.**

- **A preset is swapped for another.** Moving "on Saturday & Sunday" to a Monday gave "on Monday,
  Wednesday & Friday", as the first row stores. The form made the change itself, when the date was
  changed †. For a Saturday it offers "on Saturday", "on Saturday & Sunday" and "on (select days)"; for
  a Monday, "on Monday", "on Monday, Wednesday & Friday", "on weekdays" and "on (select days)". †
- **A hand-picked set gains the new day and keeps the old.** With days picked under "on (select days)",
  a series from Wednesday 24 March 2027 with `BYDAY=MO,WE,TH` was moved to Friday 26 March and stored
  `BYDAY=MO,WE,TH,FR`.
- **The start's own weekday cannot be left out.** In that form it is ticked and disabled. †
- **The form goes by the stored rule, not by how it was chosen.** Saturday and Sunday ticked under
  "on (select days)" reopened as "on Saturday & Sunday" †, and moving that series to a Monday stored
  `BYDAY=MO,WE,FR`, as for the preset. Tuesday alone, ticked for a Tuesday, stored `BYDAY=TU`, and
  moved to a Thursday became `BYDAY=TU,TH`.
- **An exclusion can land on a day the new rule does not give.** `BYDAY=MO,WE,TH` from 3 February 2027
  with 11 February deleted was moved two days later: the rule became `MO,WE,TH,FR` and the `EXDATE`
  13 February, a Saturday. That 11 February, a Thursday, then occurs again is *inferred* from the rule.

**What the form offers depends on the start's date** †. Weekly, in this order, each ending with
"on (select days)":

| Start | Offered |
| --- | --- |
| Monday, Wednesday or Friday | that day; Monday, Wednesday & Friday; weekdays |
| Tuesday or Thursday | that day; Tuesday & Thursday; weekdays |
| Saturday or Sunday | that day; Saturday & Sunday |

"On weekdays", moved from a Monday to a Saturday, stored plain `RRULE:FREQ=WEEKLY`. Monthly:

| Monthly series, and its move in January 2027 | Offered for the new date † | Stored |
| --- | --- | --- |
| last Tuesday (`-1TU`), 26th to Thursday 28th | on the 28th; 4th Thursday; last Thursday | `BYDAY=-1TH` |
| last Tuesday (`-1TU`), 26th to Thursday 21st | on the 21st; 3rd Thursday | `FREQ=MONTHLY`, no `BYDAY` |
| 2nd Tuesday (`2TU`), 12th to Tuesday 26th | on the 26th; 4th Tuesday; last Tuesday | `BYDAY=4TU` |
| 2nd Tuesday (`2TU`), 12th to Friday 29th | on the 29th; 5th Friday; last Friday; last weekday | `BYDAY=5FR` |

One reading fits every preset move here, and is *inferred*: a preset is replaced by the option at the
same place in the new date's list, "on (select days)" not counted, or by the first where there is none.

**The time zone, and all day on or off.** Three weekly series on Mondays from 18 January 2027, last
occurring on 1 March, had 1 February deleted and 8 February edited, and each was changed once as a
whole. The two that were timed started in `Australia/Sydney`, at 11:00 and at 12:00.

| Stored after | Zone changed to Hong Kong | Timed to all day | All day to timed |
| --- | --- | --- | --- |
| Series start | `TZID=Asia/Hong_Kong:20270118T110000`: the same clock time in the new zone | `VALUE=DATE:20270118` | `TZID=Australia/Sydney:20270118T090000`, the 9:00 the form offers † |
| Length, free/busy, default alarm | unchanged | `P1D`, `TRANSPARENT`, the all-day default | `PT1H`, `OPAQUE`, the timed default |
| `UNTIL`, before and after | `20270301T125959Z`, `20270301T155959Z`: the end of 1 March in each zone | `20270301T125959Z`, `20270301T000000Z` | `20270301T000000Z`, `20270301T125959Z` |
| `EXDATE` | `TZID=Asia/Hong_Kong:20270201T110000` | `VALUE=DATE:20270201` | `TZID=Australia/Sydney:20270201T090000` |
| `RECURRENCE-ID` | `TZID=Asia/Hong_Kong:20270208T110000` | `VALUE=DATE:20270208` | `TZID=Australia/Sydney:20270208T090000` |
| The edited occurrence's own start | 11:30 on 8 February in Sydney became 11:30 in Hong Kong | 12:30 on 8 February became floating (below) | 9 February, all day, became midnight: `TZID=Australia/Sydney:20270209T000000` |
| `VTIMEZONE` | Hong Kong's only | none | Sydney's |

**An edited occurrence with its own time stays timed in a series made all-day, and becomes
floating.** Its block then had `DTSTART:20270208T123000`, with no zone and no `Z`, beside
`RECURRENCE-ID;VALUE=DATE:20270208`, `DURATION:P1D` and `SHOW-WITHOUT-TIME;VALUE=BOOLEAN:TRUE`. It
took the series' `TRANSP:TRANSPARENT` but kept the calendar's default alarm for timed events, where the
series had gone over to the all-day one. The app shows it across both 8 and 9 February. †

In the other direction the edited occurrence took everything but the 9:00 start: `DURATION:PT1H`,
`TRANSP:OPAQUE` and the timed default alarm.

**What an edited occurrence keeps across the switch** was measured further the same day:

| Edited occurrence | Timed to all day | All day to timed |
| --- | --- | --- |
| Own title only | `VALUE=DATE` start, `P1D` | 9:00 in the zone, `PT1H` |
| Own length only: 2 hours, or 2 days | `DTSTART:20270210T000000` with no zone, `PT2H`, `SHOW-WITHOUT-TIME`, free, the timed default alarm | 9:00 in the zone, `P2D` |
| Own start: the 12:30 block above, `P1D` and with no zone, switched back | | `DTSTART;TZID=Australia/Sydney:20270208T123000`, `PT1H`, and no `SHOW-WITHOUT-TIME` |

- **A series switched back to timed gets an end-of-day `UNTIL` again**: `20270301T125959Z` for 1 March
  in Sydney, with its `EXDATE` at the clock time chosen.
- **A reminder of the series' own does not survive a switch.** Either way the series was put on the
  calendar's defaults, `X-JMAP-USEDEFAULTALERTS` `TRUE` with the default alarm. The form shows the
  default before saving and says nothing of the change †.

**An edited occurrence in another zone stays in it.** One occurrence of a weekly 9:00 Sydney series
was put in `Asia/Tokyo` at 9:00, then the series in `America/New_York`. The occurrence kept
`DTSTART;TZID=Asia/Tokyo:20270212T090000`, under
`RECURRENCE-ID;TZID=America/New_York:20270212T090000`, and the record held a definition for each of
those two zones.

**A move takes along an edited occurrence whose start has the clock digits of its name.** Measured
from 2026-12-28 to 2026-12-31 on invented series, one run each, all under "All occurrences"
([#348](https://github.com/JonathanGodley/fastmail-mcp/issues/348)):

| Series, and the change | Edited occurrence before | After |
| --- | --- | --- |
| 13:00 Sydney, clock to 15:00 | 13:00 Tokyo | 15:00 Tokyo |
| The same | 13:00, no zone | 15:00, no zone |
| The same | 12:00 Tokyo, the series' own moment | unchanged |
| The same | 14:00 Tokyo | unchanged |
| 13:00 Sydney, to New York and 15:00 | 13:00 Tokyo | 15:00 Tokyo |
| The same | 13:00, no zone | 15:00, no zone |
| 13:00 Sydney in November, to New York and 15:00 | 11:00 Tokyo, the series' own moment | unchanged, under a name at 15:00 New York |
| 13:00 Sydney in June, to New York with the clock left (2026-12-31) | 13:00 Tokyo; 12:00 Tokyo, the series' own moment | both unchanged, under names at 13:00 New York; `SEQUENCE` up by one on every block |
| 13:00 with no zone, clock to 15:00 | `T130000Z` | `T150000Z` |
| The same | in UTC, at two other clocks | unchanged |
| 13:00 Sydney, clock to 15:00 | `T130000Z` | `T150000Z` |
| The same | `T030000Z`, the series' own moment | unchanged |
| The same | `T030000Z`, under a name written `T030000Z` too | unchanged, under a name at 15:00 Sydney |
| 13:00 Sydney, to the next date | 13:00 Tokyo | 13:00 Tokyo on the next date |
| 2:30 Sydney, clock to 5:00 | 3:30 Sydney, under a name at 2:30 on a day the clocks skip that hour | unchanged, under a name at 5:00 |
| The same | 3:30 Sydney, under a name at 3:30 | 6:00 Sydney, as an extra date (below) |
| 2:30 Sydney, to floating time, nothing else | The same | 3:30, no zone, as an extra date (below) |

So the app compares the date and clock as written, whatever zone the start is in, and the moment plays no
part. One that goes with the series keeps its own zone.

**A start and a name both at the later clock of a skipped hour** (2026-12-31, one run each, on daily
series of six at 2:30 in Sydney, the edited occurrence on the day Sydney skips 2:00 to 3:00). The server
took the record as sent and listed six occurrences, that day's at 3:30; the app said the series occurs seven
times. On either change in the table the app dropped the edited block and wrote its start as an `RDATE`,
moved by as much as the series: `RDATE;TZID=Australia/Sydney:20141005T060000`, and with no zone
`RDATE:20151004T033000`. The server then listed seven, the day's own occurrence and the extra date beside it.
This server writes no extra dates: it keeps the occurrence as that day's edited one, at the same start the
app gives the extra date.

**The same name, over a start in another zone at its digits** (2026-12-31, one run, on a daily series of six
at 2:30 to 3:00 in Sydney, clock to 5:00). The edited occurrence was at 3:30 to 4:30 in Tokyo under
`RECURRENCE-ID;TZID=Australia/Sydney:20161002T033000`, and the app said the series occurs seven times. The
app moved its start, end and name each by two and a half hours, and kept it as an edited block:
`DTSTART;TZID=Asia/Tokyo:20161002T060000`, `DTEND;TZID=Asia/Tokyo:20161002T070000` and
`RECURRENCE-ID;TZID=Australia/Sydney:20161002T060000`. That name is no longer the series' own occurrence that
day, at 5:00, and the server then listed seven. This server moves the start the same way and keeps the length,
stored as a `DURATION`, but names the occurrence at 5:00, so it stays that day's edited one and none is added.

Not measured in the app under such a name: a move of that series to another date, to another named zone or to
floating time, or a start in UTC or with no zone. This server moves the start with the series' date or clock,
in its own form, and leaves it as stored where only the zone changes. It refuses to move one that ends in
another zone, or whose zone it cannot resolve.

**A time move keeps an end-of-day `UNTIL` and rewrites one left by a split.** A series ending on
5 February 2027 kept † `UNTIL=20270205T125959Z`, 23:59:59 that day in Sydney. A series whose `UNTIL`
had been left at an occurrence's clock time by "This and all future occurrences" (below) † had it
rewritten to
`UNTIL=20270131T125959Z`, the last second of the same local day.

**The occurrence picker offers three choices between a series' first and last occurrence.** For both
edit and delete they are "This event only", "This and all future occurrences" and "All occurrences".
On the first occurrence and on the last it offers two, without "This and all future occurrences".
Seen in the web app on 2026-12-25. What the third choice stores is under
["This and all future occurrences"](#this-and-all-future-occurrences) below.

**The repeat control offers a fixed menu.** Read off the web client's new-event form on 23 August
2026 (opened on the test calendar and cancelled, then used to author the four events above): the
unit is day, week, month or year, with an "every N" interval, and there are exactly three end
modes: repeats forever; "Last occurs on" a date, which is the `UNTIL` row measured above; "Occurs"
a number of times, which is the `COUNT` rows measured above. Monthly further splits into the day of
the month ("on the 23rd", following the event's own date) or the ordinal weekday ("on the 4th
Sunday", likewise). How the forever mode, the day-of-month branch and the weekly multi-day form are
stored is under "Authoring the rest of the repeat menu" above. There is no control for adding
arbitrary individual dates at all, so a series that lists its occurrences as `RDATE`s cannot be authored from this client — one found
in an account came from another client or a raw CalDAV write.

**Client noise a parser must tolerate — in both directions.** All ten resources carry
`X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE`, so that one is simply what the client writes. The
other two are not. The 22 August six carry `VALARM` blocks; **not one of the 23 August four does**.
The empty `DESCRIPTION:` line is on the 22 August six and on three of the 23 August four — every
one except the whole-series edit, which carries no `DESCRIPTION` at all. Every one of the ten is an
ordinary event nobody configured specially, so a parser must survive each of those two properties
being present *and* being absent, and must not read an absence as meaning the event came from
somewhere other than this client. What made the two passes differ on the `VALARM` was not
identified — an account-level default alarm setting is the obvious candidate and was not checked.
All four of the second pass additionally carry `STATUS:CONFIRMED` and the Cyrus `PRODID`; that is a
fact about those four, not a rule about the client, since the first pass's six are mixed.

### "This and all future occurrences"

Measured on 2026-12-25. Edit and delete both end the original series before the chosen occurrence;
edit also creates a new series, under its own UID, starting at that occurrence or where the edit
moved it.

| Series and action | The original's rule afterwards | The new series |
| --- | --- | --- |
| Forever weekly at 9:00, edit from 19 February 2027, moved to 10:00 | `RRULE:FREQ=WEEKLY;UNTIL=20270217T220000Z` | `DTSTART;TZID=Australia/Sydney:20270219T100000` + `RRULE:FREQ=WEEKLY` |
| Forever on Saturday and Sunday at 9:00, delete from 20 February 2027 † | `RRULE:FREQ=WEEKLY;BYDAY=SA,SU;UNTIL=20270218T220000Z` | none |
| Weekly, ten times †, edit from the fourth occurrence | `RRULE:FREQ=WEEKLY;COUNT=3` | `RRULE:FREQ=WEEKLY;COUNT=7` |
| Weekly, counted, delete from the fourth occurrence † | `RRULE:FREQ=WEEKLY;COUNT=3` | none |
| Forever weekly at 15:00, edit from Monday 1 March 2027, moved to Wednesday 3 March | `RRULE:FREQ=WEEKLY;UNTIL=20270228T040000Z` | `DTSTART;TZID=Australia/Sydney:20270303T150000` + `RRULE:FREQ=WEEKLY` |
| Forever weekly at 16:00, delete from Sunday 4 April 2027, the day Sydney's clocks go back | `RRULE:FREQ=WEEKLY;UNTIL=20270403T050000Z` | none |
| Forever all-day weekly, delete from 8 March 2027 | `RRULE:FREQ=WEEKLY;UNTIL=20270307T000000Z` | none |
| Weekly at 17:00 to 12 April 2027, edit from 8 March, moved to 17:30 | `RRULE:FREQ=WEEKLY;UNTIL=20270301T060000Z` | `DTSTART;TZID=Australia/Sydney:20270308T173000` + `RRULE:FREQ=WEEKLY;UNTIL=20270412T135959Z`, the end the original had |
| That new series, delete from 29 March | `RRULE:FREQ=WEEKLY;UNTIL=20270322T063000Z` | none |
| Weekly all-day to 29 March 2027, delete from 8 March | `RRULE:FREQ=WEEKLY;UNTIL=20270301T000000Z` | none |
| Weekly at 16:00 to 29 March 2027, 1 March already deleted, delete from 8 March | `RRULE:FREQ=WEEKLY;UNTIL=20270307T050000Z`, the `EXDATE` kept | none |

**On a forever series the end is the chosen occurrence's clock time one day earlier**, in UTC: 9:00 on
18 February in Sydney is `20270217T220000Z`. It is the clock time that is kept: 16:00 on 3 April is 25
hours before 16:00 on 4 April. On an all-day series it is the day before, at `T000000Z`.

**On a series that already ends on a date it is the start of the occurrence before the chosen one**,
where that one still stands: 17:00 on 1 March in the row to 12 April, and 17:30 on 22 March when the
series that made was cut in turn. The last two rows were each cut from 8 March. The all-day series,
with nothing deleted, ends at 1 March, the occurrence before. The timed one, whose 1 March
occurrence had been deleted, ends at 16:00 on 7 March, the day before, as a forever series does.
That the deletion is what made the difference is *inferred* from comparing it with the timed series
above, which had none deleted.

**A counted series can keep a count or get an end date.** The two weekly ones in the table kept a count, and so
did two fresh daily ones of eight, below; none is recorded as having had an edited or deleted occurrence. Three
daily ones of ten, 13:00 in Sydney, each with one, got an `UNTIL` on both records. Each was split once on
2027-01-01, with only the title changed. The 3 June and 6 May ones are the records of "All occurrences" and of the
delete [described above](#an-occurrence-named-with-no-time-zone), split after that first change:

| The series | Split from | The original's end | The new series' end |
| --- | --- | --- | --- |
| From 1 July 2013, the third day's edited and [named with no time zone](#an-occurrence-named-with-no-time-zone) | 2 July | `UNTIL=20130701T030000Z` | `UNTIL=20130710T030000Z` |
| From 3 June 2013, the third day's edited and named in Sydney | 4 June | `UNTIL=20130603T030000Z` | `UNTIL=20130612T030000Z` |
| From 6 May 2013, the third day's deleted | 10 May | `UNTIL=20130509T030000Z`, the `EXDATE` kept | `UNTIL=20130515T030000Z` |

Each original ends at the start of the occurrence before the chosen one, and each new series at the last start the
count gave. In the last two the form already showed "Last occurs on" when it opened. What decides between the two is
not measured ([#365](https://github.com/JonathanGodley/fastmail-mcp/issues/365)).

**An edit can change the zone, or turn all day on, from the chosen occurrence.** Two forever weekly
Sydney series from 5 February 2027 were each split at 19 February, and each original ended at its own
clock time on 18 February. The new record of the one put in Hong Kong starts at
`DTSTART;TZID=Asia/Hong_Kong:20270219T140000`, 14:00 as before. The one made all-day starts at
`DTSTART;VALUE=DATE:20270219`, with `P1D`, `TRANSP:TRANSPARENT` and the all-day default alarm.

**Later exclusions and edited occurrences follow the split.** On edit, those dated from the chosen
occurrence onward are in the new series and earlier ones stay in the original. Where the edit also
moved the date by two days, the `EXDATE` and `RECURRENCE-ID` carried over moved two days too, and the
edited occurrence's own start did not. The change also reaches an edited occurrence carried into the
new series: a new location appeared on one that had its own title †. On delete, an edited occurrence
dated after the chosen one is removed. †

**When the chosen occurrence was itself edited, the change is not made to it.** Measured on 2026-12-26 on
weekly Thursday series, 09:00 "x" with no end, whose fourth occurrence, 28 January 2027, had been
changed alone to 14:00-15:00 "own". Each was split at that fourth occurrence. The form opened
with the series' values, "x" and 09:00, not the occurrence's.

| Edit | The chosen occurrence | The later ones | The new record |
| --- | --- | --- | --- |
| Title to "NEW" | "own", 14:00 | "NEW", 09:00 | the series from 28 January 09:00, and an edited block with `RECURRENCE-ID` 28 January 09:00 |
| Time to 11:00-12:00 | "own", 14:00-15:00 | "x", 11:00 | the series from 28 January 11:00, and the edited block, its `RECURRENCE-ID` now 28 January 11:00, still starting at 14:00 |
| Title typed again as shown, nothing else | | they do not take the chosen one's values | written all the same |

After the title edit the original ended the day before and held no edited block. The numbers, stamps and
links were those of any other split.

**An edit can move the new series onto dates the original still has.** Measured on 2026-12-26 on two
fresh daily series of eight, each split at the fourth occurrence, with the date moved back to the third
occurrence's and to the second's. Both were allowed with no warning. The original became `COUNT=3` both times,
and the new record `COUNT=5` from the new date, so the dates both cover show two events.

**The records are linked by `RELATED-TO`**, on every block of each record:

- The original gains `RELATED-TO;RELTYPE=NEXT:<uid of the new record>`.
- The new record carries `RELATED-TO;RELTYPE=FIRST:<uid of the first record>`. After a second split
  the third record's `FIRST` still names the first record of the chain, and the middle record carries
  both a `FIRST` and a `NEXT`.
- Delete writes a `NEXT` too, naming a UID that no stored record has.

The new record's `CREATED` is the original's.

### Sequence numbers on a series

Measured on 2026-12-25. Every block of a record carried the same `SEQUENCE` in every read. Every
row was seen with one write between two reads.

| Change | `SEQUENCE` |
| --- | --- |
| Whole series: title, description, location, length, time, date, time zone, all day on or off, rule, or repeat turned off | raised by one |
| Whole series: free/busy, or reminder | not raised |
| The first one-occurrence change after creation: a title, a move, a length, a reminder, or a delete | 0 to 1 |
| The first one-occurrence change, a title, after a whole-series title change | 1 to 2 |
| After that, the title or the start of an occurrence not edited before | not raised |
| The title or the location of an occurrence already edited | raised by one |
| The reminder of an occurrence already edited | not raised |
| Deleting an occurrence that had not been edited | not raised |
| Deleting an occurrence that had been edited | raised by one |
| Ending a series by "This and all future occurrences", edit or delete | raised by one on the original |
| The new series that edit creates | starts at the number the original had before |

**The first change to any one occurrence raised the number in every case tried**, whatever it
changed and whether the series stood at 0 or at 1. A reminder did so as the first change, and raised
nothing on an occurrence already edited. That it is always so is *inferred* from those cases.

**The stamps go with the number.** On this account's own series, with guests and without, every
change that raised `SEQUENCE` set `DTSTAMP` and `LAST-MODIFIED` to one new time on every block.
Every change that did not raise it left them alone, and a block it added took the stamps already
there. That holds between every two kept reads of these series. An invitation this account received
differs: see ["A repeating invitation"](#a-repeating-invitation).

### A series with guests

Measured on 2026-12-25, on weekly series this account made and invited one or two `.invalid` guests to.
The stored records were read back, and what was mailed was read by the `mail` phase of
`scripts/probes/server-authored-series.probe.mjs`: each message to such a guest bounces, with the
original attached, and was matched to the change by event title and time.

**The app never asks whether to notify** †. No create, edit or delete showed a prompt, and there is
no way to save without sending. The form says everyone you invite gets an email.

**The guest lines.** At creation this account's own line is `RSVP=FALSE;PARTSTAT=ACCEPTED` and a guest's
`RSVP=TRUE;PARTSTAT=NEEDS-ACTION`. The next write drops the `RSVP` from the account's own line. No
line had a `ROLE` or a `SCHEDULE-` parameter, and every block was `STATUS:CONFIRMED`.

Measured by probe on 2026-12-28 (`guests2`), on one event sent with two guests who have real
mailboxes, one line bare (`ATTENDEE:mailto:…`) and one with `RSVP=TRUE;PARTSTAT=NEEDS-ACTION`: both were
stored as sent, each gaining `SCHEDULE-STATUS=1.1`, and two invitations were delivered. The guest whose
line was stored with `RSVP=TRUE;PARTSTAT=NEEDS-ACTION` had both in each invitation. The other's line was
bare in one and `PARTSTAT=NEEDS-ACTION` in the other, with `RSVP=TRUE` in neither. The organiser's own
was `PARTSTAT=ACCEPTED` in both.

A second run that day (`guests2`, then `mail`) sent one event with two invented `.invalid` guests, their
lines written the same two ways, and could tell which invitation went to which. Both lines were again
stored as sent, each gaining `SCHEDULE-STATUS=1.1`, and one invitation went to each guest. In the one to
the guest stored bare, that guest's own line reads `PARTSTAT=NEEDS-ACTION` with no `RSVP=TRUE`; in the
one to the other, that guest's own line reads `RSVP=TRUE;PARTSTAT=NEEDS-ACTION`. What a recipient's mail
program then asks was not looked at.

On a second event, one guest was sent as `RSVP=TRUE;PARTSTAT=NEEDS-ACTION;SCHEDULE-AGENT=NONE`. The line
was stored exactly as sent, and no message for that guest was found two minutes later, though a bounce
can take longer.

**A guest who stays keeps their answer when the app changes the guest list** (2026-12-28). One event that
does not repeat was made and edited in the web app, with invented `.invalid` guests, and read back after
each save. `…` marks what is left out.

| Save | The first guest's line | `SEQUENCE` |
| --- | --- | --- |
| Made with one guest | `ATTENDEE;EMAIL=…;RSVP=TRUE;CUTYPE=INDIVIDUAL;PARTSTAT=NEEDS-ACTION;JSID=…:mailto:…` | 0 |
| That guest set to "Going" in the status picker the edit form has beside each guest | `…RSVP=FALSE;CUTYPE=INDIVIDUAL;PARTSTAT=ACCEPTED…` | 0 to 1 |
| A second guest added | `…CUTYPE=INDIVIDUAL;PARTSTAT=ACCEPTED…`, with no `RSVP` | 1 to 2 |

The second guest was stored `…RSVP=TRUE;CUTYPE=INDIVIDUAL;PARTSTAT=NEEDS-ACTION…`. The organiser's own line
was made as `…RSVP=FALSE;CUTYPE=INDIVIDUAL;CN=…;PARTSTAT=ACCEPTED…`. Read seconds after the event was made,
neither line had a `SCHEDULE-STATUS`. Nobody typed the `EMAIL`, `CUTYPE` or `JSID`; whether the app or the
server adds them was not determined. Not measured: a guest who stays and has a stored name, role or
delivery status, and a guest who stays on a repeating event.

**A new time resets the answers** (2026-12-28). On another such event with two `.invalid` guests, one stored
`…RSVP=FALSE;…;PARTSTAT=ACCEPTED…`, moving the start an hour later in the web app stored both guests as
`…RSVP=TRUE;…;PARTSTAT=NEEDS-ACTION…` and raised `SEQUENCE` by one. Switching the event to floating time at
the same clock, which stored a `DTSTART` with no `TZID`, reset them the same way.

**The server keeps them on an organiser's CalDAV write.** Measured by probe on 2026-12-29 (`answers`), with
one invented `.invalid` guest stored `RSVP=FALSE;PARTSTAT=ACCEPTED`, which the first write of each case
stored as sent. The second made the change below and raised `SEQUENCE` by one. Every write was accepted, and
read back as sent with the answer kept:

- nothing but `SEQUENCE`;
- start and end an hour later, with the guest lines as read back, and with them as first written;
- only the end an hour later;
- only the title;
- a weekly series moved whole by an hour;
- one occurrence of a weekly series moved by an hour as a new edited block, the answer kept on both blocks.

That the web app's client makes the reset above is *inferred* from the two measurements together. The
client speaks JMAP, and a reset by the server on a JMAP write would fit both as well; that has not been
measured.

**Which changes reset them** (web app, 2026-12-28 and 2026-12-29). Each case had two invented guests stored
`PARTSTAT=ACCEPTED`, every event was years in the past when edited, and each record was read back over CalDAV
after its save. "Reset" is a line stored `RSVP=TRUE;PARTSTAT=NEEDS-ACTION`, and "kept" one still `ACCEPTED`.

| Event | Change | Answers |
| --- | --- | --- |
| Single | start an hour later; switched to floating time at the same clock; made all-day | reset |
| Single | title only; place only; length only, the start unchanged; a guest added | kept |
| Weekly series in a named zone | one occurrence moved an hour, "This event only" | reset on the new edited block, kept on the series' own |
| Weekly series in a named zone | moved two hours, "All occurrences" | reset on the series' own block and on its edited block, whose own start did not change |
| Weekly series in a named zone | moved two hours, "This and all future occurrences" | kept on the new record and on the cut original |

The organiser's own line stayed accepted in every case on a single event, and each save of one raised
`SEQUENCE` by one.

Another time zone or another clock is a change of start there even at the same moment. Web app,
2026-12-29, with two invented guests, each save read back over CalDAV:

| Event | Change | Guests before | Answers |
| --- | --- | --- | --- |
| Single | Australia/Sydney to Australia/Brisbane at the same date and clock, the same moment | both accepted | reset, `SEQUENCE` raised by one |
| Single | 11:00 Australia/Brisbane to 10:00 Asia/Tokyo, the same moment | both accepted | reset, `SEQUENCE` raised by one |
| Single | 2:30 to 3:30 in America/New_York on 2012-03-11, the same moment, since daylight saving skips 2:30 | both accepted | reset, `SEQUENCE` raised by one |
| Single | one day later at the same time and zone | one tentative, one declined | reset |
| Series with no end | "All occurrences", Australia/Sydney to Australia/Brisbane, the first at the same moment | both accepted | reset on the series' own block |
| The same series, in Australia/Brisbane | one occurrence, "This event only", to Australia/Sydney at the same clock and moment | both accepted | reset on that occurrence's block, kept on the series' own |
| Single, stored by CalDAV in UTC | the end only; the app also rewrote the start in Australia/Sydney, the same moment | both accepted | reset, `SEQUENCE` raised by one |
| Weekly series, stored by CalDAV in UTC | "All occurrences", the end only; the start stayed as stored, in UTC | both accepted | kept, `SEQUENCE` raised by one |

**The server stores a reset sent over CalDAV exactly as sent.** Measured by probe on 2026-12-29 (`reset`), on
a single event and on a series. It did not raise `SEQUENCE` beyond what was sent.

`update_calendar_event` resets and keeps the answers in the same cases
([#329](https://github.com/JonathanGodley/fastmail-mcp/issues/329)), with one difference from the first
table: it does not raise `SEQUENCE` when only the title of a single event changes.

| Change | What was stored | `SEQUENCE` | What was mailed |
| --- | --- | --- | --- |
| Create | the series | 0 | to each guest: `REQUEST`, the series |
| One occurrence's title or time, as the first change | a block with the organiser and the guests | 0 to 1 | to each guest: `REQUEST`, that occurrence only |
| Delete one occurrence, as the first change | an `EXDATE`, and no cancelled block | 0 to 1 | to each guest: `REQUEST`, the series with the `EXDATE` |
| Whole series: title or time | as without guests | raised by one | to each guest: `REQUEST`, the series |
| Whole series: rule, with an occurrence edited on a date the new rule drops | that block is kept | 1 to 2 | to each guest: `REQUEST`, the series and the edited block |
| Whole series: only the reminder | the new alarm, in place of the default one | not raised | no message seen |
| Repeat turned off | a single event | raised by one | `REQUEST`, the event |
| Repeat turned on, on a single event | the same record, with the rule | raised by one | `REQUEST`, the series |
| "This and all future occurrences", edit | two records, as without guests | raised by one on the original, 0 on the new | `REQUEST` for each of the two series |
| "This and all future occurrences", delete | the original, ended earlier | raised by one | `REQUEST`, the original series |
| Delete the series | the record is gone | | `CANCEL` with `STATUS:CANCELLED`, the series |
| Guest b added to one occurrence, as the first change | a block naming a and b; the series still names a | 0 to 1 | to b only: `REQUEST`, that occurrence |
| Guest a then removed from another occurrence | a block with the organiser and this account and no guest; no `EXDATE` | not raised | to a: `REQUEST`, the series with that date as an `EXDATE`, and the other edited block |
| Guest b added to the series | b on the series | raised by one | to b only: `REQUEST`, the series |
| Guest a removed from the series | a's line gone | raised by one | to a: `CANCEL`, the series |
| First guest added to a series with one occurrence edited and one deleted | the same guest lines on both blocks, the `EXDATE` kept | 1 to 2 | `REQUEST`, the series and the edited block |

A message left within about two seconds of its save. That the reminder change mailed nobody is
*inferred* from no message having come.

Measured on 2026-12-26 in the same way, on a series this account organises with two guests:

| Change | What was stored | `SEQUENCE` | What was mailed |
| --- | --- | --- | --- |
| Only the reminder of one occurrence, as the first change | a block for it; new stamps | 0 to 1, on both blocks | no message seen |
| Only "show as free", on one occurrence, as the first change | a block for it; new stamps | 0 to 1, on both blocks | no message seen |
| Only "show as free", on all occurrences, as the first change | stamps kept | not raised | no message seen |
| Only "show as free", on one occurrence, on a series that already had an edited one | a block for it; stamps kept | not raised | no message seen |
| Only "show as free", on all occurrences, on a series that already had an edited one | every block free; stamps kept | not raised | no message seen |
| "This and all future occurrences", only the reminder | two records | 1 on the original, 0 on the new | to each guest: each of the two series |
| "This and all future occurrences", one guest added | two records; only the new one names the new guest | not noted | to the two guests of the original: that series; to all three: the new one |

Each was seen once. For the two "show as free" saves made as the first change, the mail was read one to two
minutes later.

### Unmeasured for repeating events

- The end written by "This and all future occurrences" on a series that already ends on a date, where the
  series is not weekly, where it is all-day and the occurrence before the chosen one was deleted, or
  where a daylight-saving change falls between those two.
- Whether an edited occurrence is still shown once a date move has put its `RECURRENCE-ID` on a date
  the rule does not give.
- A whole-series length change where an edited occurrence has a length of its own.
- A whole-series zone change where an edited occurrence has only its own title.
- A floating series with a deleted occurrence turned all-day.
- Turning all day on where an edited occurrence is in another zone than the series.
- A reminder chosen in the same save that turns all day on or off.
- How the monthly "last weekday" option is stored.
- What is stored for a start in the hour Sydney skips; only New York's was read.
- A whole-series move to a later date, or by more than a day, where an edited occurrence is on a day
  the zone skipped; only moves an hour later and a day earlier were read. Nor was the move a day
  earlier read where that occurrence is stored on the next day at the same moment as its original
  start (`DTSTART` `20111231T110000`, `RECURRENCE-ID` `20111230T110000`).
- `SEQUENCE` after changing one occurrence's description, location or length once the first
  such change has been made, except a location on an occurrence already edited.
- Removing a guest from one occurrence as the first change to a series.
- What is stored for the default-reminders flag when repeating is turned off, and on an invitation
  received from someone else that repeats or follows the calendar's default reminders.
- Two occurrences of a series swapped onto each other's starts.
- Whether deleting an invitation answered "maybe" or "no" mails the organiser by default; only
  deleting single occurrences of a series answered "no" was read.
- A change other than a switch to floating time to an event whose stored end is in another zone than its
  start. That switch was read on a single event, for both sides and for the start alone, and on a whole
  series with one such occurrence.
- A series stored in UTC put into a named zone.
- Whether guests' answers are kept when only a new end is given to one occurrence of a series stored
  in UTC, or to a single event stored in UTC in an hour that comes twice.
- A series turned all-day and back where an edited occurrence has only its own length, or a start in
  another zone.
- Whether a change to reminders alone, on an event with guests that does not repeat, mails the guests.
- Which side produces these stored states, the web client or the server. The client speaks JMAP, so
  a CalDAV write has to be taken to need to write them itself. What the server was seen to do on its
  own to a CalDAV write of a series is under
  ["The platform: writing and expanding a repeating event"](#the-platform-writing-and-expanding-a-repeating-event).

### Departures from the app the operator ruled to keep

Ruled on 2027-01-01. Each is a place where this server knowingly does not do what the web app does.

- **Edited occurrences that share a start.** The app stores them in the order they were edited. This server
  reorders them where that makes the calendar server list something at every start: see
  ["Two occurrences at one start"](reference/calendar.md#two-occurrences-at-one-start).
- **An edited occurrence stored and named at the later clock of an hour that daylight saving skips.** When
  the whole series is then moved to another clock or to floating time, the app stores that occurrence as an
  extra date, and a series of six is listed as seven. This server keeps it as an edited occurrence at the
  same start, and six are listed, because these tools do not edit a series that has extra dates.
- **One occurrence switched to floating time while another is in a time zone this server cannot read.** The
  app saved the change. This server refuses it until such a zone can be read
  ([#351](https://github.com/JonathanGodley/fastmail-mcp/issues/351)).

### How this server's writes render in the client

The section above reads the client's bytes. This reads the client's *pixels*, for bytes this server
wrote — the same comparison run backwards, and the only way to find out whether the client agrees
with what the create path says it produced.

**Method, and the instrument.** On 23 August 2026 the four events below were authored through this
server's own create path (`create_calendar_event`, driven against the built `dist/` over the MCP
harness, no participants) into a collection minted by
`scripts/probes/server-authored-events.probe.mjs` with `MKCALENDAR`, and each was opened in the
Fastmail **web** client the same day. The account's configured zone was `Australia/Sydney`, on AEST
at the time. This is a fourth method in this file. Also measured in passing: the
`MKCALENDAR`'d collection appeared in the client's calendar list under its display name with no
further step.

| What this server wrote | What the client showed |
| --- | --- |
| `DTSTART;TZID=Australia/Sydney:20260826T100000` + `DTEND;TZID=Australia/Sydney:20260826T110000` (`timeZone` omitted, so the configured zone was written), `PRODID:-//fastmail-mcp//CalDAV//EN`, no `VTIMEZONE` | `10:00 AM – 11:00 AM AEST (1 hour)`, with no zone annotation |
| `DTSTART;TZID=Asia/Hong_Kong:20260826T100000` + `DTEND;TZID=Asia/Hong_Kong:20260826T110000` (`timeZone: "Asia/Hong_Kong"`), no `VTIMEZONE` | `12:00 PM – 1:00 PM AEST (1 hour)` with a second line `10:00 AM – 11:00 AM HKST` |
| `DTSTART;VALUE=DATE:20260827` + `DTEND;VALUE=DATE:20260828` | `Thursday, August 27, 2026` |
| `DTSTART;VALUE=DATE:20260828` + `DTEND;VALUE=DATE:20260831` (an **exclusive** end) | `Friday, August 28, 2026 – Sunday, August 30, 2026 (3 days)` |

Note that all four end with `DTEND`, the form `create_calendar_event` writes for an event that does
not repeat. The client writes `DURATION` on some resources, and this server's parser reads both — see
"Storage serialisation varies by path" above. What this server stores for a repeating event is in
[How a repeating event's length is stored](reference/calendar.md#how-a-repeating-events-length-is-stored).

**A bare `TZID` with no `VTIMEZONE` renders exactly as one of the client's own events does.** The
client's own timed events are stored with a `VTIMEZONE` that Cyrus's JMAP→iCalendar converter adds
(`icalcomponent_add_required_timezones`; both timed rows in the authoring table); the client itself
sends none, and at the time of this 22-23 August measurement this server wrote none either. The
popup for the explicitly-zoned event was identical in format to the client's own zone-picker
reference event, whose popup (read on 23 August in the same web client) gave
`11:00 AM – 12:00 PM AEST` over `9:00 AM – 10:00 AM HKST`. So the absence had no visible effect in
the Fastmail client, which resolves the zone name itself. **This did not measure interoperability**:
whether a `VTIMEZONE`-less resource resolves the same way in some *other* CalDAV client was never
tested.

**Repeating events show as the client's own do.** On 2026-12-25 `create_calendar_event` wrote nine
series through the `create` phase of `scripts/probes/server-authored-series.probe.mjs`, and each was
opened in the web client the same day: weekly with no end, on two weekdays, with reminders, and in
`Asia/Hong_Kong`; monthly by "2nd tuesday" and by day of month; every second day; yearly; and
all-day weekly. All nine showed as ordinary repeating events, with the client's own repeat wording,
and Edit offered the client's three choices. An occurrence that `update_calendar_event` had given a
title and a location of its own showed both.

One bound on this whole subsection: a client popup is not a byte-level check. The bytes in the table's
left column were verified by the probe's CalDAV `REPORT` fetch-back of the stored resource, and only the
right column is pixels.

## The platform: whether the server will hand this one a `VTIMEZONE`

Where this server could get a `VTIMEZONE` for the zones it writes, rather than leaving a bare
`TZID` (the interoperability question the subsection above leaves open, #166), is a question about
the server, not the client. RFC 7808 timezone data distribution would supply one by zone name, and
Cyrus implements that service, so asking for it would be the cheap answer. **Cyrus implementing it
is not evidence Fastmail exposes it.** The service is gated on a per-deployment config switch, and
no amount of source reading says which way that switch is set on an account, which is why this was
measured.

**Measured on 17 September 2026** by `scripts/probes/calendar-tzdist.probe.mjs` — raw CalDAV and
HTTP over bare `fetch`, one account, read-only, creating nothing. This is a fifth method in this
file: neither the client's pixels nor a stored resource, but what the server answers when asked for
something it may not serve.

**RFC 7809 time zones by reference is off on this deployment.** Four negatives, all measured:

| What was asked | What came back |
| --- | --- |
| `OPTIONS` on the calendar home, reading the `DAV:` header | `1, 2, 3, access-control, extended-mkcol, resource-sharing, calendar-access, calendar-auto-schedule, calendar-query-extended, calendar-availability, calendarserver-sharing, inbox-availability` — no `calendar-no-timezone` |
| `PROPFIND` for `CALDAV:timezone-service-set` on the calendar home | `HTTP/1.1 404 Not Found`, inside a `207` |
| `CALDAV:calendar-timezone-id`, asked in the same `PROPFIND` as the row above | `404`, in the same `207` |
| `GET` for the tzdist service at `/.well-known/timezone`, at `/.well-known/`, at `/tzdist/capabilities` and at `/dav/tzdist/capabilities` | `404` on all four |

**What makes the first two positive evidence rather than silence.** Each is emitted under exactly one
condition. Cyrus sets `ALLOW_CAL_NOTZ` if and only if its tzdist namespace is enabled
(`imap/http_caldav.c:725`, inside `if (namespace_tzdist.enabled)`), and that single flag gates both
the `calendar-no-timezone` feature token (`imap/httpd.c:3235`) and what `propfind_tzservset` answers
(`imap/http_caldav.c:6782`). A deployment with the service on would have said so in both places, and
a `404` on a property is the server answering rather than a request going astray. That is what
separates this row from an absence of evidence.

Read it alongside the sibling fact this file's read side already rests on:
`scripts/probes/calendar-window-frames.probe.mjs` found no `CALDAV:calendar-timezone` on the
collection or on the calendar home. Together they say the whole time-zones-by-reference family is off
here, not that one property happens to be missing.

**What follows for this server.** Any `VTIMEZONE` it embeds has to come from somewhere other than the
platform. `src/vtimezone.ts` generates one from Node's own ICU timezone data (#166): not
byte-identical to Cyrus's own, but resolving to the same offsets across the event's span; the
shipped model is in [docs/reference/calendar.md's "Writing calendar times"](reference/calendar.md#writing-calendar-times) and
`docs/conventions.md`'s "VTIMEZONE residual".

**Dated, not permanent.** One account, one deployment, one day. A config switch is exactly the kind
of thing that changes with no announcement, so re-ask rather than cite this row as settled: the probe
reproduces all four rows above, prints PASS/FAIL per condition and needs no fixture. (The zone-id row
is reported there, not gated.) **What it does
not cover** is whether the service is reachable on some other Fastmail host or for some other
account, and whether Fastmail serves timezone data by any route that is not RFC 7808. Neither was
measured.

### A 404 at this host names a tier before it names a fact

`caldav.fastmail.com` sits
behind nginx, and **nginx answers root paths itself** rather than passing them to the CalDAV backend:
`GET /.well-known/caldav` returns an nginx `301` to `/dav/calendars`, which is a proxy rewrite and
not Cyrus's own well-known bootstrap. So a `404` on a root path here is a fact about the edge and
says nothing about what the backend implements.

Two consequences for any probe at this host that reads a status code:

- **Ask the backend through a prefix that provably reaches it.** `/dav/` does, since every
  authenticated CalDAV request in this repo's probes succeeds there. `/tzdist/capabilities` and
  `/dav/tzdist/capabilities` both returned `404` above, and only the second says anything about the
  backend.
- **Identify the responder by its error page, not by `Server:`.** Both tiers answer under
  `Server: nginx`. The backend builds its error pages through its own markup helper, which stamps a
  `color-scheme` style attribute on the `<html>` element; the proxy's stock page carries none. The
  probe attributes an unmarked body to the proxy, which claims less about the backend and is the
  conservative reading.

**What this does not settle** is the proxy's routing table. Which prefixes reach the backend was not
enumerated — only that `/dav/` does, and that two root paths do not.

## The platform: what a task collection declares

The calendar tools tell a task collection from an event calendar by the component set it declares:
they offer a collection only when it declares no set or one that includes `VEVENT` (#197). They also
hide a collection named `DEFAULT_TASK_CALENDAR_NAME`, whatever it declares.

**Measured on 16 November 2026** by `scripts/probes/calendar-component-set.probe.mjs` — raw
`PROPFIND` over bare `fetch`, one account, read-only. Every calendar collection in the calendar home
(there were several) declared `VEVENT` only in `CALDAV:supported-calendar-component-set`, and none carried the display
name `DEFAULT_TASK_CALENDAR_NAME`. The only other entries were the scheduling inbox and outbox.

**Documented by Fastmail, not measured.** Fastmail's help centre (fastmail.help article
1500000279841, read 19 November 2026) says the backend supports `VTODO` and `VJOURNAL` for a
compatible CalDAV client, that this is not thoroughly tested, and that there is no frontend support.

**A task collection a client makes itself declares `VTODO`, and works. Measured on 30 December 2026**
by `scripts/probes/calendar-vtodo-write.probe.mjs`: raw CalDAV over bare `fetch`, one account, one
run, in a scratch collection deleted afterwards.

- `MKCALENDAR` with a `supported-calendar-component-set` of `VTODO` alone was accepted (`201`), and
  the collection then declared exactly `VTODO`. So the component set tells such a collection from an
  event calendar.
- A `VTODO` with a `DUE` carrying a `TZID` and no `VTIMEZONE` was stored (`201`) and read back with
  every sent line unchanged and none added: the server supplied no `VTIMEZONE`.
- A `PUT` with `If-Match` on the current ETag that set `STATUS:COMPLETED`, `COMPLETED` and
  `PERCENT-COMPLETE:100` was accepted (`204`) and stored as sent. The same `PUT` under the ETag it
  replaced was refused `412`.
- A `calendar-query` with a `VTODO` comp-filter found the task and one with a `VEVENT` comp-filter
  did not. A `time-range` inside the `VTODO` filter matched when it covered `DUE` and not a year
  later; the window was a month wide, so the zone `DUE` was read in is not shown.
- The collection's sync-token and ctag changed with each write, and a `sync-collection` `REPORT`
  from each earlier token named the one changed resource.

**A repeating task with a reminder is stored as sent, and a `time-range` follows its rule. Measured on
30 December 2026** by `scripts/probes/calendar-vtodo-repeat.probe.mjs`: the same method, one run, five
invented tasks dated 2036 in a scratch collection deleted afterwards. Four repeat weekly and one is a
one-off, the control; each has `DTSTART` and `DUE` carrying a `TZID`, and a pop-up `VALARM`.

- Each was stored (`201`) and read back with every sent line unchanged and none added, `RRULE` and
  `VALARM` included.
- One occurrence was completed two ways, each on its own task with `If-Match` (`204`), and each
  read back as sent with nothing added: `DTSTART` and `DUE` moved to the next occurrence on the
  series block; and a second block with `RECURRENCE-ID` carrying `STATUS:COMPLETED`, `COMPLETED` and
  `PERCENT-COMPLETE:100`. A third task was given `STATUS:COMPLETED` on the series block itself with
  the rule kept, and was stored the same way; that completes the whole series, as the expansion
  below shows. The alarm stayed on every block that was sent with one.
- A `time-range` inside the `VTODO` filter matches by occurrence. A window before the first
  occurrence matched nothing, one on it all five tasks, one wholly between the second and third
  nothing, and one on the third alone, and one 52 weeks on, the four repeating tasks and not the
  one-off. After the completions, the task whose series was moved on no longer matched the window on
  its old first occurrence; the other two matched every window as before.
- A filter for `COMPLETED` not defined matched all five open tasks. Afterwards it left out only the
  task completed on its series block. A task whose one occurrence is completed in a `RECURRENCE-ID`
  block still matches.
- `<C:expand>` returns one block per occurrence in the window, with `RRULE` stripped, `DTSTART` and
  `RECURRENCE-ID` in UTC at that occurrence, and the alarm on each. The first occurrence has no
  `RECURRENCE-ID`, unless it is a stored occurrence block. A stored occurrence block that is
  completed comes back `STATUS:COMPLETED` and the rest of its series `NEEDS-ACTION`; a series
  completed on its series block comes back `STATUS:COMPLETED` on every occurrence. **`DUE` is not
  moved**: every occurrence made from the rule carries the stored `DUE` line of its series, so a
  later occurrence's `DUE` is earlier than its `DTSTART`, and its due time has to be worked out by
  the reader. The stored occurrence block's own `DUE` equalled its series', so the run does not
  show which of the two an expanded stored block carries.
- The fourth repeating task, never rewritten, read byte for byte the same after the other writes,
  under the same ETag.

**A task whose `DTSTART` equals its `DUE` is stored as sent, with its `VTIMEZONE` beside it. Measured
on 31 December 2026** by `scripts/probes/calendar-task-shape.probe.mjs`: one run, nine invented tasks
dated 2036 and with no alarm, in a scratch collection deleted afterwards. Each was stored (`201`) and
read back with every sent line unchanged and none added, so no `VALARM` either.

- **Start equal to due:** a one-off task and a weekly one with no end, each with `DTSTART` and `DUE`
  at the same time under a `TZID`.
- **Zone definition:** the `VTIMEZONE` sent in the same record, for all five tasks with a `TZID`.
- **A clock time daylight saving skips:** `DTSTART` and `DUE` both at 02:30 on 2036-10-05 in
  Australia/Sydney kept that clock time.
- **The collection:** `MKCALENDAR` as tsdav's `makeCalendar` builds it, with a display name and a
  component set of `VTODO` alone, was accepted (`201`). The collection declared exactly `VTODO`, and
  its display name, plain ASCII, read back as sent.
- **Dates and rule ends:** a date-only `DTSTART` equal to its `DUE`; and a weekly rule with a `COUNT`
  and one with an `UNTIL`, each on a start with a `TZID` and on a date-only one. On the date-only start
  the `UNTIL` was a UTC date-time (`20360304T000000Z`), and it was stored that way.
- **No dates:** a task with neither `DTSTART` nor `DUE` was given neither.
- **Done:** the one-off task rewritten with `If-Match` to `STATUS:COMPLETED`, `COMPLETED` and
  `PERCENT-COMPLETE:100` was accepted (`204`) and stored as sent, `VTIMEZONE` included.

**Still `unmeasured`:** what a task collection made by a third-party to-do app declares, and one
carrying the name `DEFAULT_TASK_CALENDAR_NAME`, since the account had neither when read; whether a
display name outside plain ASCII is stored as sent; anything the server does to a task later
than the read that follows a write; whether an alarm on a task ever fires or is mailed; a task with
an `EXDATE`, or one with an email alarm, since no probe sent either; deleting a single task, since
each probe deleted only its whole collection; what a `time-range` or `<C:expand>` makes of a rule
with an end, a date-only task or an undated one; whether the server will store a task and a calendar
event in one record; whether it ever answers a task `PUT` or `DELETE` with a multi-status (`207`)
reply; and whether completing, editing or deleting a task that another app gave attendees or an
organizer sends them mail. Nothing here says what any Fastmail screen shows.

**Dated, not permanent.** One account, and each write probe has run once. A task list that a CalDAV
to-do app creates later would change what the read-only probe finds, so re-run it rather than cite
this as settled.

## Authoring: what a reply prefills as recipients

Reading the client's pixels again, this time on the **mobile** app and against a compose form rather
than an event popup: press a reply action on a message, then read the To, Cc and Bcc the form comes
up with, against the headers of the message it was pressed on. Measured on **10 September 2026**, one
message, both reply actions.

**One method only, and why that settles it.** A compose form is not a stored object, so the
`mailboxIds`-diff method at the top of this file has nothing to read here — there is no second
reading to agree with the first. What the form displays IS the outcome being measured, in the way
stored bytes are in the calendar section: the row records what the client put in the field, not an
inference about what it would send.

**The view.** The account's own **Sent** copy of a message it had sent to itself: `From` the
account's own address, `To` the account's own address, `Cc` empty, and a **`Bcc` list of several entries that
included the account's own address**. The message carried **no `Reply-To` header**. Addresses,
display names and subject are deliberately not recorded here — the row is about the shape.

| Action pressed | To | Cc | Bcc |
| --- | --- | --- | --- |
| Reply | the account's own address | empty | the original's entries, whole, in the original's order, the account's own address among them |
| Reply All | the account's own address | empty | the original's entries, whole, in the original's order, the account's own address among them |

Three things follow.

- **A `Bcc` list is carried into the reply, not dropped.** This is the whole reason for the row: a
  blind list is invisible in the composed draft, so nothing about the reply form says where the
  message is going unless you already knew.
- **Nothing is removed for being the account's own address, and nothing for already being
  addressed.** The account's address was in the `To` the form prefilled *and* in the `Bcc` it
  prefilled, from a single press. That is the opposite of the rule the client applies to `Cc`, where
  the account's own identities are dropped.
- **Reply and Reply All agree.** On this message the two actions produced identical forms, so the
  Bcc carry is not a property of the "all" variant.

**Unmeasured.**

- **`Reply-To`.** The message carried none, so what a `Reply-To` header does to this shape is
  `unmeasured`. Nothing here says whether it changes the `Bcc` carry at all.
- **A message with a `Bcc` header that the account RECEIVED.** Not measured, and not readily
  measurable: a submitting server strips `Bcc` before delivery, which is *why* the header's presence
  marks the account's own copy of something it sent. That reasoning is derived, not observed here.
- **An IMPORTED message carrying a `Bcc` header** — one moved into the account by a migration or an
  upload rather than written by this account's own submission. Whether the client treats it the same
  way is `unmeasured`.
- **The web client.** This row is the mobile app only. Whether the web client prefills the same way
  was not looked at.

## Authoring: what the compose box makes of a typed recipient

Typed into the web app's compose box on **29 December 2026**, one text at a time, and read back as the
recipients the box showed (#330, #336). The last column is what a recipient field of `draft_email` and
`edit_draft` does with the same text, as a string or as one array entry: the same, except where the box
loses a name or a recipient, which is refused.

| Typed | The compose box | This server |
| --- | --- | --- |
| `a@example.com; b@example.com` | two | two |
| `a@example.com b@example.com` | two | two |
| `a@example.com; Ann <b@example.com>` | `a@example.com`, and Ann at `b@example.com` | the same |
| `a@example.com Ann <b@example.com>` | `a@example.com`, and Ann at `b@example.com` | the same |
| `Ann <a@example.com>; b@example.com` | two | two |
| `Ann <a@example.com> Bob <b@example.com>` | Ann only; Bob is dropped | refused |
| `ann@example.com via List <l@example.com>` | `ann@example.com`, and "via List" at `l@example.com` | the same |
| `bob@example.com <bob@example.com>` | `bob@example.com`, once | the same |
| `Ann a@example.com <b@example.com>` | `a@example.com` and `b@example.com`; the word Ann is dropped | refused |
| `a@example.com <b@example.com>` | two | two |
| `'ann@example.com' via List <l@example.com>` | one | one |
| `root@server1 <alerts@example.com>` | one | one |
| `Ann Lee (ann@example.com) <l@example.com>` | one, named Ann Lee | one, with the name kept whole |
| `"old@example.com" <new@example.com>` | one, named `old@example.com` | the same |
| `Acme; Sales <s@example.com>` | Sales at `s@example.com`, and `Acme;` left as invalid text | refused |

## The platform: answering an invitation

`respond_to_calendar_event` (#198) answers an invitation by changing only this account's `PARTSTAT`
and writing the event back with a plain CalDAV `PUT`. Whether Fastmail's scheduling layer turns that
write into a reply to the organizer is the fact it rests on.

**Measured on 17 December 2026** by `scripts/probes/calendar-rsvp-reply.probe.mjs`, one account. A
temporary calendar collection held one event organised by an address at `.invalid`, with the
account's first calendar-user address as a `NEEDS-ACTION` attendee. After a `PUT` that changed that
`PARTSTAT` to `ACCEPTED` (sent with `If-Match` when the read before it returned an etag), the `ORGANIZER` line carried `SCHEDULE-STATUS=1.1`, and
the bounce from the `.invalid` organizer carried an attached original with `METHOD:REPLY` and
`PARTSTAT=ACCEPTED`. Before the `PUT` there was no `SCHEDULE-STATUS`.

**Unmeasured.**

- **`DECLINED` and `TENTATIVE`** through a `PARTSTAT` `PUT`, inferred from the `ACCEPTED` case. (The
  probe's cleanup deleted the collection, and that delete sent a reply with `PARTSTAT=DECLINED`; that is
  a different write.)
- **An address in the set other than the first.** The probe answered as the first address only; that an
  invitation to an alias in the set is answered the same way is inferred from the set's role.
- **When the server stays silent.** That it sends nothing for an address outside the scheduling
  address set, for an `ORGANIZER` or attendee line carrying a `SCHEDULE-AGENT` other than `SERVER`, for
  an event with no organizer address, for a cancelled event, or for an event past its historical
  cut-off (by default 7 days after it ends) is derived from upstream Cyrus's source, not measured here.
  `respond_to_calendar_event` refuses an event as soon as it has ended, which is stricter than that
  cut-off.

## The platform: reminders on a calendar event

A reminder is a `VALARM` inside the `VEVENT`. The `reminders` parameter of the calendar write tools
(#200) rests on how Fastmail stores one, and on a second mechanism: an event can follow its
calendar's default reminders instead of carrying its own.

**Measured on 21 December 2026** by `scripts/probes/calendar-alarms.probe.mjs`, one account, with
raw CalDAV `GET` and `PUT` in collections the probe made and deleted.

- **A new event with no alarm and no flag has no reminder.** It is stored as sent.
- **`X-JMAP-USEDEFAULTALERTS;VALUE=BOOLEAN:TRUE` on a new event makes it follow the defaults.** Sent
  with no alarm, it read back with one alarm the server added: `ACTION:DISPLAY`, a `UID`,
  `X-JMAP-DEFAULT-ALARM;VALUE=BOOLEAN:TRUE`, and a `DESCRIPTION` equal to the event's `SUMMARY`. The
  flag line gained an `X-JMAP-ATAG` parameter. The alarm did not come from the collection's CalDAV
  `default-alarm-vevent-datetime` property, which the probe had set to a different offset.
- **The flag and an explicit alarm do not combine on a new event.** Sent with both, the event read
  back with the server's default alarm only.
- **A flagged event written back as read, with a new `SUMMARY`, keeps following the defaults**: one
  alarm, whose `DESCRIPTION` is the new summary.
- **Any write that changes a flagged event's alarms turns the flag off.** As read plus one more
  alarm gave two alarms and the flag `FALSE`; as read without the default alarm gave none; alarms
  stripped with a plain `TRUE` flag gave none. On an event with an explicit alarm and no flag,
  stripping the alarm and adding a `TRUE` flag also gave none. So a plain `PUT` cannot put an
  existing event back on its calendar's defaults; one with a request header can (measured on a
  series, below). On a series, a `PUT` that gives one occurrence its own reminder does this to the
  whole record, unless a request header stops it, and the web app's own change does not: see
  [below](#one-occurrences-reminder-and-the-default-reminders).
- **Explicit alarms are stored as sent**: a `DISPLAY` alarm, an `EMAIL` alarm with an `ATTENDEE` equal
  to the CalDAV login, and an `EMAIL` alarm with no `ATTENDEE`.
- **What the web client writes.** One event made there with an alert, an email reminder and a second
  alert had no `X-JMAP-USEDEFAULTALERTS` line. Each alarm had a `UID` and
  `TRIGGER;RELATED=START:<duration>`; a `DISPLAY` alarm carried `DESCRIPTION:Reminder`; the `EMAIL`
  alarm carried one `ATTENDEE` equal to the CalDAV login and no `SUMMARY` or `DESCRIPTION`. This
  server writes the same lines, the `EMAIL` alarm's missing `SUMMARY` and `DESCRIPTION` included,
  though RFC 5545 §3.6.6 asks for both.
- **What is stored on one account.** Of 924 event resources, 760 held at least one alarm and 21 had
  the flag `TRUE`; the most alarms on one resource was 9. Nearly every alarm was a relative
  trigger; both `DISPLAY` and `EMAIL` occur, as do triggers after the start and `EMAIL` alarms
  addressed to someone other than the login.
- **The tools' own write path agrees** (the probe's `server` phase, through the built server, which
  writes with `If-Match`). A create with no `reminders` read back with the server's default alarm and
  `usesDefaultReminders`; with `[]`, no alarm and no flag; with a pop-up and an email reminder, those
  two alarms as written. An update that added a reminder kept the stored alarms, and the read list
  passed back unchanged left them byte for byte the same. A removal was refused without
  `replaceReminders`, leaving the stored bytes untouched, and applied with it. Adding a reminder to
  the event that followed the defaults left the flag `FALSE` and both alarms stored.

**Measured on 22 December 2026** in the web client, on events made for the test in a collection
the probe's `create` phase minted, read back by its `dump` phase and deleted
([#200](https://github.com/JonathanGodley/fastmail-mcp/issues/200)).

- **What the client offers on a timed event.** Presets from "when the event starts" through 5, 10,
  15 and 30 minutes, 1 and 2 hours, and 1 and 2 days before, then a custom form: an amount, a unit
  (minute, hour, day, week) and before or after.
- **What it offers on an all-day event.** "On the day", or a number of days or weeks before, each
  **at a clock time**, 9:00 AM unless changed. There is no amount-and-unit form.
- **What it stores** is the offset from the start, written in weeks or days when they divide it and
  otherwise in hours and minutes. 14 days and 2 weeks are one stored value. On an all-day event the offset counts from midnight at the start of the day.

  | Entered | Stored `TRIGGER` value |
  | --- | --- |
  | when the event starts | `PT0S` |
  | 120 minutes before | `-PT2H` |
  | 90 minutes after | `PT1H30M` |
  | 36 hours before | `-PT36H` |
  | 25 hours after | `PT25H` |
  | 2 days before, 3 days before | `-P2D`, `-P3D` |
  | 14 days before | `-P2W` |
  | 1 week before | `-P1W` |
  | all-day, on the day at 9:00 AM | `PT9H` |
  | all-day, 1 day before at 9:00 AM | `-PT15H` |
  | all-day, 1 day before at 12:00 AM | `-P1D` |
  | all-day, 1 week before at 9:00 AM | `-PT159H` |

  The `reminders` parameter takes those two forms and writes these values: the probe's `server`
  phase, the same day, passed nine of the entries above through the built server and read the
  same stored values back.

  A whole number of days is stored as days however it is entered. On a second test event the
  same day, three custom reminders on a timed event stored:

  | Entered | Stored `TRIGGER` value |
  | --- | --- |
  | 24 hours before | `-P1D` |
  | 48 hours before | `-P2D` |
  | 1440 minutes before | `-P1D` |

  So the client counts a day as 24 hours when it writes, and the server does the same: 24 hours
  and 1 day are one reminder. A day in a stored duration is a calendar day (RFC 5545 §3.3.6),
  so such a reminder fires at the same clock time the day before, an hour off 24 across a
  daylight-saving change, here as in the client.

**Unmeasured.**

- **Which calendars have defaults, and what they are.** Upstream Cyrus keeps them per calendar and per
  user, separately for timed and all-day events; a flagged event can have no alarm at all (see the
  client-authored events above).
- **What an email reminder says and who receives it.** Upstream Cyrus builds the message from the
  event and takes recipients from the alarm's `ATTENDEE`; Fastmail's notifier is not in upstream, and
  no reminder was left to fire.

## The platform: writing and expanding a repeating event

**Measured on 2026-12-25** by `scripts/probes/server-authored-series.probe.mjs`
([#146](https://github.com/JonathanGodley/fastmail-mcp/issues/146)), one account. Of the
phases named here, `invite`, `guests2` and `answers` wrote events with guests. `raw4` and `raw5` ran on
2026-12-26, `raw6` on 2026-12-27, `raw7` on that day and the next, `raw8`, `raw9` and `guests2` on
2026-12-28, and `answers` on 2026-12-29. Its phases are named beside their results: `create` and `tool`
wrote through this server's own tools, `app` through them on two series made by hand in the web
client, `raw` by the probe's own CalDAV requests, on invented series of four occurrences, and
`raw2` to `raw9`, `invite`, `guests2` and `answers` by its own requests on the events described where they are named. "Lists" means the server's own expansion.

### Through this server's tools

- **A new series is stored and expanded as asked** (`create`). For each of the nine shapes under
  ["How this server's writes render in the client"](#how-this-servers-writes-render-in-the-client),
  the stored `RRULE`, `DTSTART` and number of reminders were the ones asked for, and the server
  listed exactly the starts the probe had worked out. The clock time held across Sydney's April change.
- **A change to one occurrence is stored and shown, on either kind of series.** `tool` made a title
  change, a time move, a second change to an edited occurrence, a title change on an all-day series
  and a reminders change; `app` made a title and a reminders change on each of the web client's two
  series, one of them with its first occurrence deleted. Every one was accepted, and the expansion
  showed it. The occurrence's block was the series' block, or the one it already had, with that
  change made. No other stored block and no other listed occurrence differed in anything but
  `SEQUENCE`, except where a reminders change ended the default reminders (below).
- **The expansion carries the block's `SEQUENCE` and `DTSTAMP`**: the changed occurrence was listed
  with the raised number and the write's own stamp in all nine changes. The build measured raised the
  number on every block at every change, which the web client
  [does not](#sequence-numbers-on-a-series).
- **`get_calendar_event` with `occurrence`** gave the right title, times and location for an
  unedited, an edited and a moved occurrence (`tool`).

### One occurrence's reminder and the default reminders

Both of the web client's series followed the calendar's default reminders: the flag was `TRUE`, with
one alarm marked as the default. A title change on one occurrence left the flag `TRUE` on both blocks,
each with its default alarm. Giving another occurrence one reminder of its own then turned the flag
to `FALSE` on **every** block: the series, the occurrence edited before, and the new one (`app`). The
web app making the same change takes the flag off the changed occurrence's block alone (see
["Editing one occurrence of a series"](#editing-one-occurrence-of-a-series)).

**The request header `X-Cyrus-rewrite-usedefaultalerts: F` stops this** (`raw2`). Two weekly series
following the defaults were each sent a `PUT` adding one edited occurrence with its own reminder, the
series block's flag `TRUE` and the edited block's `FALSE`. Without the header the series block came back
`FALSE`, as above; with it, the series block came back `TRUE`. Both kept every alarm as sent, and
neither answer carried an `ETag`. One series was tried each way.

**A block needs no flag line to have its own reminders, or none** (2026-12-28). In the web app, on
series that followed the defaults:

- An occurrence whose reminder was removed with "This event only" was stored with no
  `X-JMAP-USEDEFAULTALERTS` line and no `VALARM`, and the app shows no reminder on it. The series' block
  and every other edited block kept the flag `TRUE` and the default alarm.
- The reminder removed with "All occurrences" left neither on any block: the series' own and every edited
  one that had followed the defaults lost both, and an edited one that already had none was unchanged.

Written by probe with the header above (`raw8`), each block was stored, and listed by the expansion, as
sent, and gained no default alarm:

| Case | The block written | Sent with |
| --- | --- | --- |
| a | an edited occurrence | no flag line, one alarm of its own |
| b | an edited occurrence | no flag line, no alarm |
| c, d | the same two | the flag `FALSE` |
| e | the series' own | no flag line, one alarm of its own |
| f | the series' own | no flag line, no alarm |
| g | the series' own | the flag `FALSE`, no alarm |
| h | an edited occurrence | no flag line, the default alarm as stored, one alarm of its own |
| i | the series' own | no flag line, the default alarm as stored, one alarm of its own |

In a to d, and in h, the series' block stayed `TRUE` with its default alarm. In h and i the default
alarm kept its mark as the calendar's default; whether it later follows a change to the calendar's
defaults has not been measured.

**With that header, a write can put a series back on the defaults** (`raw4`, 2026-12-26). A series
with a reminder of its own was written back with the flag `TRUE`:

| The write | Stored, and listed by the expansion |
| --- | --- |
| With the header, the alarm removed; the flag had been `FALSE`, or absent | flag `TRUE` and the calendar's default alarm |
| With the header, the old alarm left in; the flag had been `FALSE` | the same, the old alarm gone |
| Without it, the alarm removed | flag `FALSE` and no alarm |
| Without it, the old alarm left in | flag `FALSE` and the old alarm |

**A new record needs the header too, where only one block has its own reminder** (`raw4`). The series
block was sent with the flag `TRUE`, and an edited occurrence with `FALSE` and its own alarm. With the
header both were kept. Without it the edited occurrence was put on the defaults and lost its reminder.

**The other occurrences kept their reminders** (`app`). Their blocks still held the alarm marked as the
default, and the flag and `SEQUENCE` were all that differed on them. Of the 28 other occurrences
listed of the weekly series, and the 3 of the daily one, every one still had its reminder, at the same
time; each did differ in some other property besides `SEQUENCE`, which the run did not name. What a later change to the calendar's defaults does to them was not tried.

### A reminder's lines, as stored and as listed

Measured by probe on 2026-12-28 (`raw9`): one series and one edited occurrence of it were written, each
block with the four reminders below. The record was then read back, and the server's expansion asked for it. Each
block had four reminders as sent, as stored and as listed, and the results were the same on both.

| Reminder | Lines sent | Stored | Listed |
| --- | --- | --- | --- |
| Email | `ACTION:EMAIL`, `TRIGGER:-PT30M`, `SUMMARY`, `DESCRIPTION`, an `ATTENDEE` other than this account | as sent | as stored |
| Pop-up that repeats | `ACTION:DISPLAY`, `TRIGGER;RELATED=START:-PT45M`, `REPEAT:2`, `DURATION:PT5M`, `DESCRIPTION` | as sent | as stored |
| Pop-up at a set time | `ACTION:DISPLAY`, `TRIGGER;VALUE=DATE-TIME:20360130T220000Z`, `DESCRIPTION` | as sent | as stored |
| Audio | `ACTION:AUDIO`, `TRIGGER:-PT20M`, `ATTACH;VALUE=URI:https://probe.invalid/sound.wav` | `ATTACH:https://probe.invalid/sound.wav`, the rest as sent | as stored |

The server added no line to any of them, an id included: none was sent with one. Whether any of these
reminders goes off or mails was not measured.

### What a write answers, and what is then stored

One new record without the default-reminders flag and one with it, each then changed under
`If-Match`, sent a stale tag, and put back (`raw`):

| | No flag | Flag `TRUE`, sent with no alarm |
| --- | --- | --- |
| The answer to each of the first two writes carries an `ETag` | yes, the new record's equal to the next `GET`'s | no; the `GET` does |
| A `GET` after the new record returns | the text sent | the text sent plus the default alarm and `X-JMAP-ID`, with the flag's own line rewritten |
| A `GET` after a new `SUMMARY` returns | the text sent | the text sent but for the default alarm's `DESCRIPTION` |
| A write with a stale `If-Match` | `412` | `412` |
| The earlier text written back under the current tag | accepted, and read back the same | accepted, and read back the same |
| The first `ETag` returns with that text | yes | no |

### Exclusions

- **An `EXDATE` equal to `DTSTART` removes the first occurrence and nothing else**, on a zoned, an
  all-day and a UTC series alike. It was accepted and stored as sent, a `COUNT=4` series then listed
  occurrences 2, 3 and 4, and those kept their `RECURRENCE-ID`s.
- **The form of the value matters.** For a later occurrence:

  | Series | `EXDATE` | Effect |
  | --- | --- | --- |
  | zoned | the zone and clock | excluded |
  | zoned | the same instant in UTC | excluded |
  | zoned | the date alone, `VALUE=DATE` | **nothing excluded**, though the write was accepted |
  | zoned | two values, on one line or on two | both excluded |
  | all-day | `VALUE=DATE` | excluded |
  | UTC | the UTC instant | excluded |

### What a window lists

- **A window with nothing left in it can still answer with the record.** 14 hours either side of an
  excluded start, on all three kinds of series, the answer was the record with no event in it, not
  the absence of a response.
- **An edited occurrence is listed where it is, not where it was.** For one moved three days, a window
  on its new start listed it, and one on its original start answered with the record and no event.
- **An occurrence moved forward onto the next one's start hides it.** With occurrence 2 of a daily
  series moved onto the start of occurrence 3, which was unedited, the server listed one block there,
  the moved occurrence 2, and occurrences 1, 2 and 4 in all. That only one occurrence is listed at any
  instant, whichever way they came to share it, is derived from the Cyrus source: an occurrence moved
  back onto an earlier one, and two edited occurrences at one start, were not measured
  ([two other cases](#two-occurrences-at-one-start) were). The web app
  shows both events, whether the one was moved forward or back †.
- **One record can be expanded alone**, by a `calendar-multiget` carrying `expand`, or by a
  `calendar-query` filtered to its `UID`, with or without a time range beside the filter. Each answered
  that record only, with the same occurrences as a query over the whole calendar.

### Two occurrences at one start

Measured by probe on 2026-12-26 (`raw5`), on a window that spanned every date. The server lists one
occurrence at any start, and counts an all-day one as starting at midnight UTC, which was 11:00 in
Sydney on these dates. Each record was accepted and stored as sent.

| Series, and its edited occurrences | Listed at that start | Control, all listed |
| --- | --- | --- |
| All-day, weekly; 10 February 2027 edited to 11:00 in Sydney on 17 February, a date of the series | the edited one, not the series' own of 17 February | edited to 12:00 |
| Daily at 11:00 in Sydney; 10 February made all-day on 12 February | the edited one, as a date, not the series' own of 12 February | the series at 9:00 |
| Daily at 10:00; Y is 12 February moved to 14:00, and X is 10 February moved to 12 February at 10:00, the start Y left; X stored before Y | nothing: X is not listed, and Y is, at 14:00 | X at 12:00 |
| The same, Y stored before X | X, and Y at 14:00 | X at 12:00 |

So an edited occurrence leaves its old start free only to one stored after it in the record.

**The web app stores edited occurrences in the order they were edited, and shows those the server does
not list.** Measured in the app on 2026-12-28, on a daily series, each change with "This event only":

- **Two occurrences moved onto one start** were stored in the order they were edited. The app's month
  view showed both; the server's expansion listed only the one stored later.
- **A later edit of a third occurrence** left those two in their stored order, and its block was stored
  last.
- **An occurrence with an earlier date, edited after ones with later dates**, was stored last too.
- **One occurrence moved onto another's start, and that other then moved away**: the first stayed
  stored before the other, and the expansion listed nothing for it. The app showed both.

### A start the clocks skip, and a start with no zone

- **A start in a skipped hour is stored as sent, and listed an hour later that day only** (`raw3`).
  Weekly at 02:30 in New York from 14 March 2027, when 2:00 to 3:00 is skipped, was listed at
  `073000Z`, which is 3:30 there, and from the next week at `063000Z`, which is 2:30. The same
  series begun a week earlier had its 14 March occurrence at `073000Z` too.
- **The zoneless block the web app leaves in an all-day series is listed as UTC** (`raw3`). An
  edited occurrence stored as `DTSTART:20270208T123000`, `DURATION:P1D` and `SHOW-WITHOUT-TIME` came
  back from the expansion with `DTSTART:20270208T123000Z`, `DURATION:PT86400S`,
  `RECURRENCE-ID;VALUE=DATE:20270208` and `SHOW-WITHOUT-TIME`.
- **An edited occurrence can name a skipped time by either clock** (`raw6`). In a series
  weekly at 02:30 in Sydney, the occurrence of 3 October 2027, when 2:00 to 3:00 is skipped, was moved
  to 15:00. Named `20271003T023000` or `20271003T033000`, it was stored as sent and replaced the
  series' own: one listed that day, with `RECURRENCE-ID:20271002T163000Z`. Named `T043000`, the
  control, it was listed beside the series' own.
- **The web app names it by the skipped time** (`raw6`). A new title for that occurrence
  alone stored `DTSTART` and `RECURRENCE-ID` both at `20271003T023000`. All occurrences then moved to
  3:30 stored the series' start and both of those lines at `T033000`.

### An untimed occurrence stored as a clock

Measured by probe on 2026-12-27 (`raw6`), on all-day weekly series whose occurrence of 10 February
2027 was stored as `DTSTART:20270210T000030` or `T100000`, with no zone, `DURATION:P1D` and
`SHOW-WITHOUT-TIME`. Each window began a day before that day did.

**The expansion lists it only when the window ends after its clock read as UTC.** An unedited
occurrence, a date, is listed when the window ends after midnight UTC of its day. So
`list_calendar_events`, which asks for 14 hours more at each end, could still miss it:

| Window ends, after the day starts | `T000030`: expansion | tool, Kiritimati | tool, Sydney | `T100000`: expansion | tool, Kiritimati | tool, Sydney |
| --- | --- | --- | --- | --- | --- | --- |
| in UTC, 15 seconds | no | yes | yes | no | yes | yes |
| in UTC, 45 seconds | yes | yes | yes | no | yes | yes |
| in UTC, 11 hours | yes | yes | yes | yes | yes | yes |
| in Kiritimati (UTC+14), 15 seconds | no | **no** | no, not yet that day | no | **no** | no, not yet that day |
| in Kiritimati, 45 seconds | no | yes | no, not yet that day | no | **no** | no, not yet that day |
| in Kiritimati, 11 hours | no | yes | yes | no | yes | yes |
| in Sydney (UTC+11), 15 or 45 seconds | no | yes | yes | no | **no** | **no** |
| in Sydney, 11 hours | no | yes | yes | no | yes | yes |

Bold marks a miss: the day had begun in the tool's zone. The tool listed an unedited occurrence in
every such window. Each occurrence was listed everywhere when the window ended 3 days in.

**00:00:30 is not the start midnight is.** The one stored at `T000030` came back as
`DTSTART:20270210T000030Z` with `RECURRENCE-ID;VALUE=DATE:20270210`, and the series' own of the next
week as `DTSTART;VALUE=DATE:20270217` with a `RECURRENCE-ID` of the same form. With the occurrence of
17 February (Y) edited too, to a plain date on the same day as the first (X):

| X, and the day both are on | Listed by the expansion |
| --- | --- |
| `T000030`, 10 February, X's own date; X sent first | X and Y, two occurrences |
| The same, Y sent first | X only |
| `T000030`, 12 February, not a date of the series; X sent first | X and Y, two occurrences |
| `T000000`, 12 February; X sent first | Y only |
| A date, 12 February; X sent first (the control) | Y only |

`list_calendar_events` gave a row for both in all five, each all-day on that date, so nothing in its
rows tells 00:00:30 from midnight.

### Stored times that do not exist

Measured by probe on 2026-12-27 (`raw7`), one record per case, in `Australia/Sydney` unless a date or
marked untimed. Times are the stored clock, and an expansion's are UTC, 11 hours behind. The tools ran
with `FASTMAIL_TIMEZONE` at Sydney. A refusal is HTTP 403 with `valid-calendar-data`, and nothing was
stored; every record accepted was stored as sent but for the rules below.

**Single events**, starting at 9:00 on 7 January 2027 unless given:

| Stored | Answer | Listed by the expansion | `list_calendar_events` | `get_calendar_event` |
| --- | --- | --- | --- | --- |
| End `20271307T100000`, `20270107T250000`, `T240000` or `T096000` | refused: "DTEND must occur after DTSTART" | | | |
| Start `20270228T090000`, end `20270230T100000` | accepted | end `20270301T230000Z` | end 2 March 10:00 | end `2027-02-30T10:00:00` |
| All-day, start `20270228`, end `20270230` | accepted | end `20270302` | end `2027-03-02` | end `2027-02-30` |
| Start `20271307T090000`, end `20271307T100000` | accepted | start and end both `20280106T220000Z` | 7 January 2028, 9:00 to 9:00 | `2027-13-07`, 9:00 to 10:00 |
| `DTEND:SOON`, `DURATION:SOON`, or `DURATION:PT2H` and `DURATION:PT5H` | refused (below) | | | |
| A blank `DURATION:` | accepted | `DURATION:PT0S` | end equal to the start | no end |

The reasons given for the last refusals were "Can't parse as DATE-TIME value in DTEND property", "Can't
parse as DURATION value in DURATION property" and "Expected zero or one instances of the property and
got 2". An end in month 13 was refused where the start was a real time, not where the start was in
month 13 too.

**One edited occurrence**, an hour long or all-day, in a weekly series of six. It stands for 28 January
2027 in a series from 7 January, for 30 September in one from 16 September (the start of 2 October), and
for 1 April in one from 18 March (the start of 3 April). The expansion listed the series' own on that
date in none of these: the edited occurrence replaced it.

| Its stored start | Listed by the expansion | `list_calendar_events` | `get_calendar_event` with `occurrence` |
| --- | --- | --- | --- |
| `20270230T090000` | `20270301T220000Z` | 2 March 9:00 | start `2027-02-30T09:00:00` |
| `20270128T250000` | `20270128T140000Z` | 29 January 1:00 | start `2027-01-28T25:00:00` |
| `20270128T096000` | `20270127T230000Z` | 28 January 10:00 | start `2027-01-28T09:60:00` |
| `20271307T090000` | `20280106T220000Z` | 7 January 2028 9:00 | start `2027-13-07T09:00:00` |
| `20270014T090000` | `20261213T220000Z` | 14 December 2026 9:00 | start `2027-00-14T09:00:00` |
| `20270200T090000` | `20270130T220000Z` | 31 January 9:00 | start `2027-02-00T09:00:00` |
| `20270114T090060` | `20270113T220100Z` | 14 January 9:01 | start `2027-01-14T09:00:60` |
| `20270114T240000` | `20270114T130000Z` | 15 January 0:00 | start `2027-01-14T24:00:00` |
| `20271002T263000`, on to 2:30 on 3 October, which is skipped | `20271002T163000Z` | 3 October 3:30 to 4:30 | start `2027-10-02T26:30:00`, end 3 October 4:30 |
| `20270403T263000`, on to 2:30 on 4 April, which comes twice | `20270403T153000Z`, the first of the two, `DURATION:PT0S` | 4 April 2:30 to 2:30 | start `2027-04-03T26:30:00`, end `2027-04-04T02:30:00+10:00`, the second |
| In UTC, `20270113T350000Z` | `00000000T000000`, `DURATION:PT1799928000S` | no row | refused: its own start cannot be read |
| In a zone named UTC, sent with no definition, `TZID=UTC:20270128T250000` | `00000000T000000`, `DURATION:PT1801188000S` | no row | start `2027-01-28T25:00:00`, end 29 January 13:00 |
| Series with no zone, `20270128T250000` | `00000000T000000`, `DURATION:PT1801188000S` | no row | refused: its own start cannot be read |
| All-day series, `VALUE=DATE:20270230` | `VALUE=DATE:20270230`, unchanged | `2027-02-30` to `2027-03-03` | refused, the same |
| All-day series, untimed, `20271330T000000` | `00000000T000000`, `DURATION:PT1832889600S` | `2027-13-30`, no end | refused, the same |
| All-day series, untimed, `20270129T240000` | `00000000T000000`, `DURATION:PT1801353600S` | `2027-01-29` to `2027-01-30` | refused, the same |

- **A start in a named zone rolls over** to the time it would be if counted on, or back. 25:00 went
  to 1:00 the next day under each of the 18 names measured (below) but `UTC`, `Etc/UTC` and `GMT`. The
  other forms were measured in Sydney only: 30 February went to 2 March, month 13 to the next January,
  day 00 to the last day of the month before, and a start that landed in a skipped hour was listed an
  hour later. `get_calendar_event` gives such a
  start as stored, beside an end counted from where it rolls to.
- **A clock in UTC, in a zone named `UTC`, `Etc/UTC` or `GMT`, or with no zone loses its date**,
  untimed or not. Each length, counted from 1 January 1970, ends where the occurrence would if its start did roll over.
  `get_calendar_event` with `occurrence` now refuses all of them: the rows under those three names were read before it did.
- **The start of 3 April is listed with no length** because it lands in
  [an hour that comes twice](#an-occurrence-in-an-hour-that-comes-twice).
- **A rolled-over start hides the series' own at that moment.** On a series of every weekday, whose own
  occurrence falls at 9:00 on 2 March, the expansion listed only the one stored at `20270230T090000`
  there. `list_calendar_events` gave both.
- **A series that starts at a time that does not exist lists once.** Weekly four times from
  `20271307T090000`, it was accepted; the expansion and `list_calendar_events` gave 7 January 2028
  9:00 only, in a window to 1 March 2028.

**Of the zone names measured, a start is counted on under all but `UTC`, `Etc/UTC` and `GMT`.** Measured
on 2026-12-28, with the occurrence of 28 January stored at 25:00 that day, for an hour, in a weekly series
at 9:00 in the same zone, unless the row says otherwise. `list_calendar_events` is in Sydney time.

| Zone of the start | Definition sent | Listed by the expansion | `list_calendar_events` | `get_calendar_event` with `occurrence` |
| --- | --- | --- | --- | --- |
| `America/New_York` | yes | `20270129T060000Z`, 1:00 there | 29 January 17:00 | start `2027-01-28T25:00:00`, end 29 January 18:00 |
| `Asia/Tokyo` | no | `20270128T160000Z`, 1:00 there | 29 January 3:00 | the same start, end 29 January 4:00 |
| `Etc/GMT-10` | no | `20270128T150000Z`, 1:00 there | 29 January 2:00 | the same start, end 29 January 3:00 |
| `Europe/London`, in summer time: the occurrence of 15 July, stored at 25:00 on 14 July | no | `20270715T000000Z`, 1:00 there | 15 July 10:00 | start `2027-07-14T25:00:00`, end 15 July 11:00 |
| `Australia/Sydney`, in a series in New York | both | `20270128T140000Z`, 1:00 in Sydney | 29 January 1:00 | start `2027-01-28T25:00:00`, end 29 January 2:00 |
| `Australia/Sydney`, the same but at 26:00 | both | `20270128T150000Z`, 2:00 in Sydney | 29 January 2:00 | start `2027-01-28T26:00:00`, end 29 January 3:00 |
| `Europe/London` in winter and `Africa/Abidjan`, at UTC+0 but not names for UTC | no | `20270129T010000Z`, 1:00 there | 29 January 12:00 | start `2027-01-28T25:00:00`, end 29 January 13:00 |
| `Etc/GMT`, `Etc/GMT+0`, `Etc/Greenwich`, `Etc/UCT`, `Etc/Universal`, `Etc/Zulu`, `UCT`, `Universal` or `Zulu` | no | `20270129T010000Z` | 29 January 12:00 | the same start, end 29 January 13:00 |
| `GMT` | no | `00000000T000000`, `DURATION:PT1801188000S` | no row | the same start, end 29 January 13:00 |
| `Etc/UTC` | no | `00000000T000000`, `DURATION:PT1801188000S` | no row | the same start, end 29 January 13:00 |
| `UTC` | yes | `00000000T000000`, `DURATION:PT1801188000S` | no row | the same start, end 29 January 13:00 |

In the New York series, 25:00 in Sydney counts on to the very time the occurrence it stands for has; 26:00
does not, and shows that the start's own zone is the one it is counted on in.

**A rule is put in the server's own order.** `RRULE: UNTIL=20270128T000000Z;FREQ=WEEKLY`, with a space
after the colon, was stored as `RRULE:FREQ=WEEKLY;UNTIL=20270128T000000Z`. So was the same rule without
the space. Each listed its four Thursdays.

**Where the definition of an invented zone gives two offsets, the later line counts; under the name
`Australia/Sydney`, neither did.** An event at 9:00 on 7 January 2027, when Sydney is eleven hours ahead,
was accepted with two `TZOFFSETTO` lines in its only definition part:

| Zone name | `TZOFFSETTO` lines, in order | Listed at |
| --- | --- | --- |
| An invented one | `+1100`, `+0900` | `20270107T000000Z`, nine hours ahead |
| An invented one | `+0900`, `+1100` | `20270106T220000Z`, eleven hours ahead |
| `Australia/Sydney` | `+1100`, `+0900` | `20270106T220000Z`, eleven hours ahead |
| `Australia/Sydney` | `+0900`, `+0500` | `20270106T220000Z`, eleven hours ahead, the offset of neither line but Sydney's own |

The Sydney two, though single events, came back with a `RECURRENCE-ID` equal to their start, and so with
a `recurrenceId` in `list_calendar_events`. For the table's first row, `list_calendar_events` gave 11:00, that moment
in Sydney, and `get_calendar_event` the stored 9:00.

### An occurrence in an hour that comes twice

Measured by probe on 2026-12-27 (`raw7`). In Sydney 2:00 to 3:00 comes twice on 4 April 2027: the first
pass starts at `20270403T150000Z`, the second at `20270403T160000Z`. Each record was accepted and stored
as sent. The first four rows are edited occurrences of a series at 9:00, the last two unedited ones of a
weekly series at 2:30 from 28 March.

| Stored start on 4 April, and length or end | Listed by the expansion | `list_calendar_events` | `get_calendar_event` with `occurrence` |
| --- | --- | --- | --- |
| 2:30, `DURATION:PT1H` | `20270403T153000Z`, `DURATION:PT0S` | 2:30 to 2:30 | 2:30 to `02:30:00+10:00` |
| 2:45, `DURATION:PT30M` | `20270403T154500Z`, `DURATION:-PT1800S` | 2:45 to 2:15 | 2:45 to `02:15:00+10:00` |
| 2:30, `DTEND` at 3:30 | `20270403T153000Z` to `20270403T173000Z` | 2:30 to 3:30 | 2:30 to 3:30 |
| 1:30, `DURATION:PT90M` | `20270403T143000Z`, `DURATION:PT1800S` | 1:30 to 2:00 | 1:30 to `02:00:00+10:00` |
| 2:30 by the rule, `DURATION:PT1H` | `20270403T153000Z`, `DURATION:PT0S` | 2:30 to 2:30 | 2:30 to `02:30:00+10:00` |
| 2:30 by the rule, the series' `DTEND` at 3:30 on 28 March | `20270403T153000Z` to `20270403T153000Z` | 2:30 to 2:30 | 2:30 to 2:30 |

- **A start in the repeated hour is taken as the first pass**, edited or not.
- **A length that ends in the second pass is listed an hour short**, below zero for the 30 minutes. The
  end written out at 3:30 on 4 April, after both passes, is listed at its real time.
- **`+10:00` marks an end in the second pass.** `list_calendar_events` gave none. `get_calendar_event` now
  gives it for the last row too, which was read before it did.
- The other occurrences of the series at 2:30 were listed an hour long.

### A rule that ends before the series starts

Weekly series from 10 March 2027 with a rule ending on 17 February (`raw4`, 2026-12-26). The web app
stores such a rule when a series is moved past its end. Each was accepted.

| The record | Stored | Listed by the expansion |
| --- | --- | --- |
| The series alone | as sent | nothing |
| With an exclusion and an edited occurrence dated before the rule's end | without the edited occurrence | nothing |
| With both dated after the rule's end | as sent | the edited occurrence only |

A series whose rule ended after its start, sent as the control, listed its four occurrences.

An edited occurrence that stands for a date after the series' start is listed wherever it starts
itself (`raw5`, probe of 2026-12-26). The one of 17 March 2027 was listed when moved to 15:30 on
12 February, before the series' start, and when left at its own time. The series' first occurrence was
listed in neither case.

### A write with no time zone definition

**The server adds none** (`raw2`). A timed event whose start and end name a zone, sent with no
`VTIMEZONE`, was accepted, the answer carrying an `ETag`, and read back with none. That held for five new
events: in `Australia/Sydney`, weekly with no end, weekly four times and not repeating; and weekly with
no end in `America/New_York` and in `Asia/Hong_Kong`. So the definitions on
[the web app's own events](#the-stored-time-zone-definition) are not something the server adds to a
CalDAV write.

**A definition this server generates is kept as it is.** The one `create_calendar_event` wrote for a
weekly Sydney series with no end, 1,210 lines, was stored as generated, and came back as sent when the
probe `PUT` a new event carrying it.

### A repeating invitation written by hand

Two weekly invitations with no end, from an organiser at `.invalid` with this account among the
guests, one of them with an edited occurrence and an `EXDATE`, were each sent as a new record with
`Scheduling-Enabled: F` and `Schedule-Reply: F` (`invite`). The phase ran twice that day and wrote a
fresh pair each time. All four were stored (`201`), with no `ETag` in the answer, and read back as
sent, the time zone definition included, but for a comma in one title that came back escaped.

That the writes mailed nobody is *inferred* from no message having come (the `mail` phase). For the
first pair none was seen in the 12 minutes before it was first answered in the web app. For the second,
none was seen in the 3 hours after it was written but the replies to later answers and deletes.

### A time zone definition that contradicts its name

Three weekly series were stored, each with a `VTIMEZONE` putting its zone at UTC-10:00, under an
invented name, `Pacific/Kiritimati` and `Australia/ACT`. All three definitions were stored as sent.
Under the invented name the server placed the first occurrence by the stored definition. **For the
two real names this run settled nothing**: each answered with four events, but the probe found no
first occurrence it could read among them. For `Australia/Sydney`, two single events did settle it: see
[Stored times that do not exist](#stored-times-that-do-not-exist).

## Availability: what the client offers on a received invitation

The web client offers no way to change the guests, title or time of an invitation this account
received, and `update_calendar_event` refuses those (#278). The client's Edit does change this
account's copy in other ways: its calendar, its colour, "show as" (free or busy) and its reminders.
`update_calendar_event` writes two of those, `transparency` and `reminders`, as the client does
(#287), and has no parameter for the other two.

**Measured on 21 December 2026** in the web client, one account. The event was written into a temporary
calendar collection with a CalDAV `PUT`, organised by an address at `.invalid`, with a second `.invalid`
guest and the account as a `NEEDS-ACTION` attendee; it had ended earlier the same day.

- **The event's panel** shows Going, Maybe and Not going, the guest list, and Edit and Delete.
- **Edit** offers the calendar, colour, "show as" and reminders, and nothing else.
- **The menu beside Edit** offers Duplicate, Download and "Email everyone invited".

**What each Edit setting writes**, measured the same day with
`scripts/probes/calendar-received-copy.probe.mjs` on an event of the same make that had not ended,
reading the stored iCalendar after each save:

- **Show as.** Free stored `TRANSP:TRANSPARENT`; back to Busy stored `TRANSP:OPAQUE`, not the
  property's removal.
- **Reminders.** A "1 hour before" alert stored one `VALARM` with `UID`, `TRIGGER;RELATED=START:-PT1H`,
  `ACTION:DISPLAY` and `DESCRIPTION:Reminder`, the shape the client writes on an event of its own.
  Removing it removed the block. No `X-JMAP-USEDEFAULTALERTS` line appeared either way.
- **Colour.** Stored `COLOR` on the event with a hex value; the collection's own colour property did
  not change.
- **Calendar.** The event left the first temporary collection and appeared in the second with the
  same `UID`, attendees and stamps.
- **In every save** `SEQUENCE`, this account's `PARTSTAT` and `DTSTAMP` stayed as stored, and the
  other properties kept their values; the client re-ordered them and added `CALSCALE`. The hand-made
  copy had no `LAST-MODIFIED`: after the first save it carried one equal to `DTSTAMP`, which later
  saves left alone.
- **Mail.** No message naming the organiser's `.invalid` address or the event's title reached the
  account that day, in any mailbox, Trash and Spam included. That address cannot receive, so a reply
  the server had tried to send would have come back as a delivery failure; that none was sent is
  inferred from that.
- **The built server**, on the same event: `transparency` to free and to busy, a reminder added and
  a reminder removed were each accepted and changed nothing else stored; `title` alone,
  `transparency` with `title` and `reminders` with `notify` were each refused with the stored bytes
  unchanged.

**Unmeasured.** An email reminder on a received invitation, in the client or through the tool: only
a pop-up was saved. An invitation delivered by email rather than written by `PUT` may show a different
panel, and may start out following its calendar's default reminders, which the hand-made copy did not.

### A repeating invitation

Measured on 2026-12-25 in the web client, on four weekly invitations
[written by hand](#a-repeating-invitation-written-by-hand) in two pairs, the second after the first had
been used. Each pair is a plain series and an "edited" one, which has an occurrence the organiser had
edited and an excluded date. The stored records were read after each save, and the mail by the `mail` phase of the same
probe.

**The app offers two scopes, one occurrence or all of them** †, for an answer, an edit and a delete.
There is no "This and all future occurrences". Edit offers the four settings above.

| Change | Invitation | What was stored | Mailed to the organiser |
| --- | --- | --- | --- |
| Maybe, on one occurrence | first pair, plain | a block for it, with this account's line `PARTSTAT=TENTATIVE`; the series' own line stays `NEEDS-ACTION` | `REPLY`, that occurrence `TENTATIVE` |
| Going, on all, after that | first pair, plain | `ACCEPTED` on the series; the occurrence answered before keeps `TENTATIVE` | `REPLY`, the series `ACCEPTED` and that block |
| Going, on all, with an occurrence the organiser had edited | second pair, edited | `ACCEPTED` on the series and on that block | `REPLY`, `ACCEPTED` |
| Delete one occurrence | first pair, plain, answered Going; second pair, plain, not answered | a block for it with this account `DECLINED`, and no `EXDATE` | first pair: `REPLY`, that occurrence `DECLINED`; second pair: no message seen (below) |
| Delete the occurrence the organiser had edited | first pair, edited, not answered | its block becomes `DECLINED`; the series' line stays `NEEDS-ACTION` | `REPLY`, that occurrence `DECLINED` |
| Delete all, on an accepted series | second pair, edited, answered Going | the record is gone, with no question asked † | two `REPLY`s, each the series and its edited block, `DECLINED` |
| Delete all, on a series not answered | first pair, edited, not answered | the record is gone | no message seen in 14 minutes |
| Reminder, on one occurrence | first pair, plain | a block for it with the alarm | no message seen |
| Reminder, on all | first pair, plain | the alarm on the series and on an edited block that had none; a block with its own keeps it | no message seen |
| Show as free, on one occurrence | second pair, plain | a block for it, `TRANSP:TRANSPARENT` | no message seen |
| Show as free, on all | second pair, plain | `TRANSP:TRANSPARENT` on the series | no message seen |

- **Each reply came within about two seconds.** Where none was seen, that nothing was mailed is
  *inferred* from no message having come. The unanswered series that was deleted had had one occurrence,
  the organiser's edited one, declined before.
- **Deleting one unedited occurrence mailed a reply on the first pair's plain series and not on the
  second's.** The first had been answered Going for all; the second had not been answered, and had just
  been set free. No message came in the 2 hours 40 minutes after the second delete. Which difference
  decides it was not isolated: deleting the occurrence the organiser had edited did mail a reply, on a
  series not answered either.
- **A new block copies the series**, with the occurrence's own start and its `RECURRENCE-ID`. The block
  of a deleted occurrence had no alarm, though its series had one.
- **An answer adds `RSVP=FALSE` and `X-DTSTAMP`** to this account's line, and in some reads
  `X-SEQUENCE=0`. The `RSVP` was gone after the next write.
- **`SEQUENCE` stayed at 0 throughout.** An answer set new stamps on every block. A reminder,
  showing all as free, and deleting one unedited occurrence kept them. Deleting the edited
  occurrence, and showing one as free, set new ones; each was the first save the app made to that
  hand-written record, which may be why.
- **An edited block was dropped once it equalled the series**, in the one case seen. On the second
  pair's plain series one occurrence was set free, then all were, and then another occurrence was
  deleted. After the delete the first one's block was gone, and the series carried an `RDATE` at that occurrence's start.
- **A declined occurrence is hidden** in day view and in the agenda, and "Show declined events" shows it
  greyed. †

Measured again on 2026-12-26, for deleting one occurrence ("Delete, this event only"):

- **It adds no `EXDATE`.** That occurrence is stored as declined, and the organiser is mailed a decline
  for it alone. That held for a series not answered and one accepted, and for a plain occurrence and
  one the organiser had moved. So the second pair's silence in the table above is not the rule for a
  series not answered.
- **On a series already declined it mailed nothing**, for either occurrence.
- **It raised no number, and moved no stamp** on a series the app had saved before. The decline was
  mailed all the same, so new stamps are not what makes the server send one.
- **Going, or Not going, on all** mailed one `REPLY` holding the series and the block of the occurrence
  the organiser had moved.
- **A series answered Not going** is hidden in the app and still stored.
- **Showing as free, alone,** on a series the app had saved before, raised no number, changed no stamp
  and mailed nothing.
- **The app asked nothing about notifying** at any of these saves. †

This server's own answers and one-occurrence deletes, sent on 2026-12-26, mailed the same as the app's.
Its whole delete of an accepted series mailed one decline, where the app's, measured on 2026-12-25,
mailed two: [Repeating invitations](reference/calendar.md#repeating-invitations).

## Authoring: adding a guest to an event that has ended

Whether the web client invites a guest added to an event that is already over decides
`create_calendar_event`'s and `update_calendar_event`'s default for such an event (#282): both invite
by default whether or not the event has ended.

**Measured on 22 December 2026** in the web client, one account, on a throwaway event in the
account's own calendar. The event had ended the previous day and was saved with no guests. It was
then edited, one guest at a `.invalid` address was added, and it was saved again. The client showed
no prompt, and within a minute a bounce for that guest arrived whose attached original was an
invitation: sent as `method=REQUEST`, carrying `METHOD:REQUEST`, with a subject beginning
"Invitation:".

## Authoring: adding a guest, and removing the last one

What the web client sends when a guest is added to an event this account organises, and when
its last guest is removed, decides `create_calendar_event`'s default (#282) and what
`update_calendar_event` does with `participants: []` (#283).

**Measured on 21 December 2026** in the web client, one account, on a throwaway event in the
account's own calendar with one guest at a `.invalid` address:

- **Adding a guest.** The guest form offers a status (Invited, Going, Maybe, Not going) and no way
  to add a guest without inviting them; it says everyone you invite gets an email invitation.
  Saving showed no prompt, and a bounce arrived whose attached original was `METHOD:REQUEST`. The
  stored event carried the `ORGANIZER` and an `ATTENDEE` line for the organiser with
  `PARTSTAT=ACCEPTED`, beside the guest's `NEEDS-ACTION` line.
- **Removing the last guest.** Saving showed no prompt. The stored event kept its `ORGANIZER` and
  the organiser's own `ACCEPTED` line, and a bounce arrived whose attached original was
  `METHOD:CANCEL` with `STATUS:CANCELLED`, subject beginning "Cancelled:".
- **Deleting the event** once it had no guests sent nothing.

## Authoring: what the client writes for a memo

A Fastmail memo is a message of its own in the `memos` mailbox, linked to the message it annotates.
`set_email_memo` (#266) writes the same shape and makes the same changes the web client makes.

**Measured on 17 December 2026** in the web client and with Fastmail's official MCP server, against a
synthetic fixture:

- **Create.** The shape `scripts/probes/memo-write.probe.mjs` writes: keywords `$memo`, `$seen` and
  `$x-me-annot-2`; one `text/plain` part; `In-Reply-To` set to the annotated message's Message-ID; the
  annotated message's own subject; headers `X-ME-Memo-For` (its `blobId`) and `X-ThreadId` (its
  `threadId`); and `$hasmemo` set on the annotated message.
- **Edit.** The client destroyed the old memo message and created a new one in the same shape, with a
  new id and a new Message-ID. `$hasmemo` stayed.
- **Clear.** The client destroyed the memo message and removed `$hasmemo`. `$x-me-annot-2` stayed on
  the annotated message.
- **The official MCP server** shows the memo on the annotated message, and still lists the memo
  message itself in its search and thread results.

**Not measured.** The probe's From was a sending identity; `set_email_memo` writes the account's
login address (the JMAP session's `username`) instead, which needs no submission scope.

## Extending this file

Add a row by **measuring the view**, never by inferring from a role's name. A role that has not been
looked at gets an explicit `unmeasured`, not a blank (a blank reads as "checked, absent") and not a guess.

Fork issue #121 is the standing audit that fills in the rest of the availability axis; #125 covers
the sibling axis this file only touches for Archive — what each client action *does* to membership
and keywords, and how the client marks the result up.
