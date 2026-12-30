# Calendar reference

Fastmail does not currently expose calendar access via JMAP API tokens — the `urn:ietf:params:jmap:calendars` scope is not available because the JMAP Calendars specification is still an IETF Internet-Draft ([draft-ietf-jmap-calendars](https://datatracker.ietf.org/doc/draft-ietf-jmap-calendars/)). Fastmail has stated they will add JMAP calendar support once the spec becomes an RFC, but there is no public timeline.

However, Fastmail fully supports **CalDAV** for calendar access via `caldav.fastmail.com`. All calendar tools use CalDAV directly.

## Calendar invitations send mail

A calendar write can make the server email people from this account: an invitation when an attendee is added, an update when the event changes, a cancellation when it is deleted, and, when you delete an invitation you received, a decline to its organizer. That is CalDAV scheduling, done server-side, so it needs no `send_draft` call and leaves no draft to inspect. The three write tools take `notify` to control it ([#114](https://github.com/JonathanGodley/fastmail-mcp/issues/114), [#271](https://github.com/JonathanGodley/fastmail-mcp/issues/271)). Every result says what the call asked of the server and why; none can say whether mail went.

- **`create_calendar_event` invites its attendees by default**, as the Fastmail web app does ([#282](https://github.com/JonathanGodley/fastmail-mcp/issues/282)): it writes ordinary attendees, whom the server invites, and lists you as an accepted attendee beside them. `notify: false` writes each attendee with `SCHEDULE-AGENT=NONE` (RFC 6638 section 7.1) and does not list you, which tells the server not to mail them, now or on any later write; `get_calendar_event` shows such an attendee as `silent: true`.
- **`update_calendar_event` and `delete_calendar_event` default to following the event.** `notify` is on when the event has not ended and, on an event you organise, at least one attendee is mailed: not silent, and not the organizer or one of your own addresses listed as an attendee. On a delete of an invitation you received it is on until the event ends (a repeating one: [below](#repeating-invitations)). An update that adds attendees to an event with none besides you is the exception, below. Otherwise it is off for an event with no `ORGANIZER`, whose attendees the server has never mailed, and for an invitation you received whose `ORGANIZER` line carries a `SCHEDULE-AGENT` other than `SERVER`, which leaves its mail to another client. On an event you organise that agent changes nothing: the server still mails its ordinary attendees. "Ended" is this server's test, the end before now (for an update, the end the change leaves), because upstream Cyrus, the server Fastmail builds on, keeps scheduling by default until an event is a week past its end (read from its source; on Fastmail, a delete a day after the end was measured still sending a cancellation). The end is `DTEND`, else the start plus `DURATION`, else a timed start or the day after a date-only one (RFC 5545 §3.6.1); an end before the start counts as the start. An end in a time zone this server cannot resolve (an Outlook zone name) has ended once it is more than 14 hours, the widest zone offset, behind now; nearer than that, and any end that cannot be read, counts as not ended.
- **`notify: false`** sends `Scheduling-Enabled: F` with the request, which suppresses that one write's mail and marks nothing on the event. A delete also sends `Schedule-Reply: F`.
- **A create, update or delete that can mail and fails** ([#304](https://github.com/JonathanGodley/fastmail-mcp/issues/304)) is looked up again. Where the event reads as asked, or is gone after a delete, the call succeeds. Where the server refused it and it reads as it was, the error is the server's own, since nobody was mailed; for a delete, an event still there but changed since it was first read counts the same, and the error says so. Otherwise the error says whether it read as unchanged or could not be told, that the guests (or, for a delete of an invitation you received, its organizer) may already have been mailed, and where to look before another try; an update's or a delete's carries `previousICalendar`, the record from before. A create that mails no one is looked up too, and its error then speaks of no guest.
- **`notify: true` on an update of an event you organise** also removes the silent mark from every attendee, which invites them; passed alone, that is the whole update.
- **`participants` on an update**: an attendee who stays keeps everything stored of them, their answer included (unless the start changes: next point), but for a new `name` you pass, where an empty one removes theirs ([#325](https://github.com/JonathanGodley/fastmail-mcp/issues/325)). That includes whether they are silent, since marking an invited attendee silent would itself send them a cancellation. A new attendee is written silent when notify is off and ordinary when it is on, and `notify: true` makes every attendee ordinary. Adding attendees to an event with none besides you does what create does: `notify` defaults to on, the attendees are invited and you are listed as an accepted attendee unless you already are, and `notify: false` writes them silent without listing you; on an event with no `ORGANIZER` it also makes you its organizer. On create and update alike, none of your own addresses is written as an attendee, so a list of only your own addresses is a list with none, and an address listed twice is written once. An update that passes `participants` is refused when the event holds an attendee line this server cannot read. If the CalDAV login is not one of this account's calendar addresses, adding attendees, here or on create, is refused. A replacement list keeps the `ORGANIZER` and every attendee line at one of your own addresses, as written, as the Fastmail web app keeps the organizer's ([#283](https://github.com/JonathanGodley/fastmail-mcp/issues/283)). So `participants: []` removes every guest, and the removed guests are sent a cancellation under the same `notify` rules as any other removal.
- **A new start resets the guests' answers** ([#329](https://github.com/JonathanGodley/fastmail-mcp/issues/329)), as in the web app ([measured](../fastmail-action-availability.md#a-series-with-guests)). When an update changes the start of an event you organise, each guest who had accepted, declined or said maybe goes back to not answered, whether or not mail goes out: with `notify: false`, on a past event and for a silent guest too, so a guest who is not mailed is not asked again. Your own lines stay, and a guest line this server cannot read is left as stored, answer included, and not counted. The preview and the result give the number of guests who had answered. A series or a single occurrence is read back after the write, and one that comes back not confirmed leaves the number out; an event that does not repeat is read back only when its write fails, so its result otherwise reports the reset as sent. With `series: true` it covers the series and every edited occurrence, and with `occurrence` that occurrence alone; `fromOccurrence` resets none. A start counts as changed when its date, clock or time zone does, the same moment in another zone included, or when it goes between a date, a time with a zone and a time without one. So on an event stored in UTC that does not repeat, a new end alone resets them when it rewrites the start in a time zone; a whole series stored in UTC keeps its start in UTC, and a new end alone resets nothing there.
- **Passing `start`, `end`, `location` or `participants` for an event with attendees that does not repeat** raises its stored `SEQUENCE` by one, any parameters on the line kept, and so does making an event repeat, with or without attendees. Such a call is refused, with nothing written, where the stored number is not a whole number that can go up by one within the format's range (2147483647), or is stored more than once ([#300](https://github.com/JonathanGodley/fastmail-mcp/issues/300)). A call that raises nothing, such as one that passes only `title`, is still taken.

**Which event is which.** `get_calendar_event`'s `organizer` tells the two cases apart. Where it is one of this account's scheduling addresses (the CalDAV `calendar-user-address-set`, which the server matches it against, so an alias counts), the event is yours: a delete with notify on asks the server to cancel it for its attendees. Where it is anyone else, the event is an invitation you received: a delete with notify on asks the server to send that organizer a **decline**, so pass `notify: false` to drop one quietly. An update or delete of an event with an `ORGANIZER` reads that address set first, and refuses, changing nothing, when it cannot be read; the approval preview then says it cannot tell. An event with no organizer has nothing to schedule.

**On an invitation someone else organises, only `transparency` and `reminders` can be changed** ([#287](https://github.com/JonathanGodley/fastmail-mcp/issues/287)), in a call that passes nothing else (`replaceReminders` and `clearFields: ["transparency"]` included); any other field, `notify` among them, refuses the whole call. That is what the Fastmail web app's Edit changes on a received invitation, beside its calendar and colour, which no tool here sets. Such a write always goes with scheduling off, so it mails no one, and it leaves `SEQUENCE`, `DTSTAMP` and `LAST-MODIFIED` as stored (a copy with no `LAST-MODIFIED` gets one equal to its `DTSTAMP`, as the web app's save gives it). For part of a repeating one, see [Repeating invitations](#repeating-invitations).

This is the one hole in the draft-first posture, and it matters most if you are relying on tool names for permissions: gating `send_draft` gates every message you *compose*, and gates none of this. A caller that can reach the three write tools can pass `notify: true`, and `respond_to_calendar_event` always mails (it takes no `notify`). An operator who needs the guarantee that nothing leaves the account has to deny `create_calendar_event`, `update_calendar_event`, `respond_to_calendar_event` **and `delete_calendar_event`** alongside `send_draft`; delete belongs on that list because it takes no `participants` and so reads like a local removal. All of this holds for a repeating event too, whichever part of it a call names.

An email reminder ([Reminders](#reminders)) is also mail the server sends with no `send_draft` call, but only to this account's own CalDAV login, never to a guest, and `notify` does not govern it.

### Repeating events with guests

`notify` works on a repeating event you organise as on a single one, for every part a call can name ([#146](https://github.com/JonathanGodley/fastmail-mcp/issues/146)). Left out, it goes by the guests of that part and by when that part ends. With `occurrence` that is the occurrence's own guests and end; a delete of one also reaches the guests of the series, since what is stored is an exclusion on the series. With `series` and `fromOccurrence` it is every guest of the series, and the end of its last occurrence, edited ones counted; a series with no end, or with a rule this server cannot work out, never counts as ended. Neither does one that had an occurrence still to come before the change and has none after it, as where the repeat is taken off or the rule made shorter, since its guests still have those occurrences on their calendars.

What the calendar server sends for each change, measured on 2026-12-26 for this server's own writes on a series with two invented guests, except where a row says otherwise. It is the same as [for the web app's writes](../fastmail-action-availability.md#a-series-with-guests):

| Change | Who is mailed what |
|---|---|
| A repeating event is made, or an event is made to repeat | each guest: the series |
| The whole series changed | each guest: the series, with any edited occurrences |
| The repeat taken off | each guest: the single event left |
| One occurrence changed | each guest of it: that occurrence alone |
| One occurrence deleted | each guest: the series with that date excluded, not a cancellation |
| A guest added to one occurrence, or to the series | that guest alone: the occurrence, or the series |
| A guest taken off one occurrence | that guest alone: the series with that date excluded |
| A guest taken off the series | that guest alone: a cancellation |
| One occurrence and every later one changed, whatever changes | each guest of either series: each one they are on; for a change of reminders alone, or a guest added by it, measured in the web app |
| One occurrence and every later one deleted | each guest: the series with its new end |
| The whole series deleted | each guest: a cancellation |
| Nothing but reminders or free/busy changed, of the series or of one occurrence | no one: this server sends such a write with scheduling off, even with `notify: true`. In the web app it mailed no one either |

**Guest lists.** `participants` with `occurrence` is that occurrence's own list, and an occurrence left with no guest is not deleted. With `series` the list also goes to each edited occurrence whose guests were the series', and with `fromOccurrence` it is the new series' list. The first guests of a series with none are invited, with you as its organizer. Every write that can mail puts the organizer on each block that lacks it, because Cyrus schedules a record only where its first block names one (read from its source).

**Nothing is undone once mail may have gone.** The checks after a write put the earlier record back where it went wrong, and a second write would mail the guests again. So with mail on the record is left as written, and the result says what is stored, carries the record from before as `previousICalendar`, and says that another try can mail the guests again. What becomes of a change with `fromOccurrence` that lands only in part is [below](#changing-or-deleting-one-occurrence-and-every-later-one). Two things are therefore checked before such a write: that the series is still what the call read, before a change with `fromOccurrence`; and, for `occurrence`, that the time zone definition stored in the record gives, on that day, the offset this server goes by, since the change could otherwise reach another one. A definition with a part that states its start or an offset twice, or that leaves out one of its changes, gives none. With `notify: false`, and where no guest is reached, everything is undone as described below.

### Repeating invitations

A repeating event someone else organises can be answered, deleted, and have its `transparency` and `reminders` changed, one occurrence at a time (`occurrence`) or all together (`series: true`) ([#146](https://github.com/JonathanGodley/fastmail-mcp/issues/146)). `fromOccurrence` is refused, since the Fastmail web app does not offer it on an invitation. Every block of the record must name the same organizer. What is stored follows [what the web app was measured to do](../fastmail-action-availability.md#a-repeating-invitation).

| Call | What is stored | Organizer mailed |
|---|---|---|
| Delete `occurrence` | that occurrence as declined, with no reminder and no exclusion; your answer to the series stays | by default until that occurrence has ended, unless the organizer has cancelled it |
| Delete `series` | the record is gone | by default if you have answered the series and its last occurrence has not ended, unless the organizer has cancelled it |
| Update `occurrence` or `series` | the new free/busy or reminders | never |
| Answer `occurrence` or `series` | see [Answering an invitation](#answering-an-invitation) | always asked for |

- **Mail.** `notify` decides a delete either way, and `notify: false` stores the same. Where the organizer's line or yours leaves replies to another client, none can be sent, and `notify: true` changes nothing. "On" means the server may mail the organizer: deleting one occurrence mails nothing where the series was already declined. Where the series does not list you, a delete of it goes by your answers to the occurrences that do and are neither ended nor cancelled. A repeat rule `create_calendar_event` could not make has ended once its end date is safely past; before that, and with a count, whether it has ended cannot be told, and it counts as not ended. That a series answered tentative or declined is deleted with mail on is derived, not measured.
- **What was mailed**, measured on 2026-12-26 for this server's own writes on test invitations: one reply for an answer to a series, and one for an answer to one occurrence; one decline of that occurrence for a delete of one, on a series not answered and on an accepted one; one decline for a delete of an accepted series. Nothing for a change of only reminders or only free/busy, for a delete of one occurrence of a declined series, for a delete of a series not answered, or with `notify: false`.
- **A declined occurrence is still listed** by `list_calendar_events`, as an ordinary row; the web app hides it. Deleting it again is refused as already declined.
- **Every occurrence.** Free/busy also changes on an edited occurrence that had the series' value (derived), and reminders on one that had the series' or none of its own.
- **Checks.** The record is read back, and judged by the times, texts, free/busy, reminders and your answer, not by other marks on your attendee line, which the server and the web app both change. After a decline of or an answer to one occurrence, the server's listing must also show it on that occurrence and newly on no other: a stored time zone definition that contradicts its name can put it on another. A write to one occurrence with mail off that went wrong is put back. With mail on nothing is put back, and the result says the organizer may already have been mailed and carries `previousICalendar`.
- **Extra dates.** An edit in the web app can leave an extra date that the repeat rule gives anyway. A series with only such dates is taken, and the line is left as stored; on a rule `create_calendar_event` could not make, the dates are not checked. A date the rule does not give is refused.

## Answering an invitation

`respond_to_calendar_event` exists to send mail: answering an invitation emails its organizer your reply, one email for each of your addresses it answers. It sets the `PARTSTAT` parameter on the event's own `ATTENDEE` lines for this account and, for an event that does not repeat, writes the record back with every other byte as stored, because an attendee may change only its own status; Fastmail's calendar server then mails the organizer an iTIP `REPLY` (measured, see [docs/fastmail-action-availability.md](../fastmail-action-availability.md#the-platform-answering-an-invitation)). An attendee inside an alarm is the alarm's recipient and is never touched.

"This account" is the event's scheduling address set: the `calendar-user-address-set` of the calendar the event is in when that calendar carries one, and the CalDAV principal's otherwise, which is the order upstream Cyrus, the server Fastmail runs, takes them in. Addresses are compared as Cyrus compares them: `mailto:` is removed only at the very start, the rest is percent-decoded byte by byte (an invalid `%` sequence is kept as written), nothing is trimmed, the comparison stops at a NUL character as Cyrus's does, and only the letters A-Z are compared without regard to case, so a look-alike such as the Kelvin sign for K, or a stray space, is not your address. The CalDAV login name is not added to the set, because Cyrus schedules only for addresses in it, and an answer under any other address would change the status and mail nobody. The calendar's own set is passed over only when the server answers that the calendar does not carry one; any other answer that cannot be read is refused, as is a set holding no `mailto:` address. These rules are derived from upstream Cyrus's source, not measured on Fastmail.

Every case CalDAV shows in which the calendar server would mail nobody is refused before anything is written. Derived from upstream Cyrus's source:

- an event with no organizer address: no `ORGANIZER`, or a first `ORGANIZER` (the one Cyrus reads) that is empty or `mailto:` alone. A first `ORGANIZER` that is a URI of another kind, or an address without text on both sides of an `@`, is refused too, which is stricter than Cyrus;
- an organizer, or a line of yours, carrying a `SCHEDULE-AGENT` other than `SERVER`, which tells the server that something else delivers that mail;
- a cancelled event (`STATUS:CANCELLED`).

Also refused:

- your own event (its organizer is one of your addresses, with or without `mailto:`), and an event that does not list any of your addresses;
- an event that has already ended, judged in the configured zone as `list_calendar_events` places an event in a window, and an event whose start, or the end it states, cannot be read. This is stricter than Cyrus, which by default still replies until 7 days after the event ends;
- a repeating event where the call names no part of it, or both parts.

**A repeating invitation** is answered for one occurrence (`occurrence`) or for all (`series: true`) ([#146](https://github.com/JonathanGodley/fastmail-mcp/issues/146)). One occurrence gets a block of its own with the answer, unless it has one, and your answer to the series stays. An answer to all goes on the series and on each edited occurrence, but not on one you had answered by itself, which keeps its answer and is counted in `keptAnswers`: one whose status is neither `NEEDS-ACTION` nor the series' own. As in the web app, your line also gets `RSVP=FALSE`, `X-SEQUENCE` and `X-DTSTAMP`, every block gets a new `DTSTAMP` and `LAST-MODIFIED`, and `SEQUENCE` is not raised. A cancelled series is refused; a cancelled occurrence only stops an answer to itself, and an answer to all leaves it as it is. An occurrence that has ended is refused, and so is a series whose last occurrence has. The record is read back afterwards: where the answer is not shown to be stored, `unconfirmed` says what is known and carries `previousICalendar`, and nothing is written back, since the organizer may already have been mailed.

Where the invitation lists one of your addresses on more than one line, that address is judged by its first line, the one Cyrus reads: if that line already carries the answer, none of the address's lines is written, since a change to a later one would mail nobody. Answering with the status your addresses already carry writes nothing, sends nothing and returns `unchanged: true`.

Some cases in which the server may mail nobody cannot be seen over CalDAV, so they are not refused: a resource the calendar server has flagged as a draft, a calendar with scheduling switched off, and an address set held only by the owner of a calendar shared with you.

## What an `eventId` resolves to

`get_calendar_event`, `update_calendar_event`, `delete_calendar_event` and `respond_to_calendar_event` all resolve an id through one lookup, so these rules hold identically on the read and on every write ([#137](https://github.com/JonathanGodley/fastmail-mcp/issues/137)), except where a bullet below says the tools differ.

- **Two forms, and both are always tried.** An `eventId` may be the event's `id` or the `url` from a `list_calendar_events` row; the lookup asks every calendar for that id **and** resolves the url form, then unions what comes back.
- **The id is asked of the server**, one CalDAV `calendar-query` per calendar. If the server refuses that query, **the call fails**; there is no fallback to a full scan.
- **A url is resolved against this account's own calendars, and nothing else.** A url pointing anywhere else is never requested and comes back as not-found. See [Security model](../security-model.md).
- **An empty or whitespace-only `eventId` is rejected** rather than searched for.
- **The writes need every record matched to the id whole** ([#239](https://github.com/JonathanGodley/fastmail-mcp/issues/239)): its data, an event in it with an id, its `url` and its entity tag. Where any of those is missing for a record the id query or the url fetch matched, `update_calendar_event`, `delete_calendar_event` (an occurrence delete included) and `respond_to_calendar_event` change nothing. The refusal names each such record by its calendar and `url`, or names the calendar whose answer pointed at the calendar itself rather than at a record. A record read whole whose own id differs from the one passed, in letter case for example, is not a copy and does not count.
  - Where nothing came back for the id's url form and another copy was read whole, the refusal offers that copy's `url`.
  - Where you passed a url whose record was read whole, and the record that did not come back whole matched that url only as an id, the refusal offers the addressed record's own id if that id reaches it alone.
  - Where the record at the url you passed did not come back whole, the refusal offers no handle.
  - Wherever it offers no handle, it asks you to retry: the refusal lifts if what was missing comes back, and a record stored without it cannot be updated or deleted through this server.
- **`get_calendar_event` names a record it matched and could not use as this event** (a record missing its data, an event, its `url` or its entity tag, or holding no event): where it can answer with another copy, it adds an `unreadableCopies` array naming each such record's calendar and `url`, with a trailing `Note:`; where it cannot, it fails with an error naming them rather than reading the id as not-found. A record the id search matched that came back with its event data but without its entity tag or `url`, under an id that differs from the one passed, is not named, though the writes still refuse on it. Where the server answered with an address outside the calendar it was asked, that address is not given: the record is named by its calendar and described as at an address outside it. A record that came back with its event data and entity tag but no id is answered, and is not also listed as a copy it could not use.
- **An answer this server cannot read whole fails the call** ([#239](https://github.com/JonathanGodley/fastmail-mcp/issues/239)). Where a calendar answers any read in the lookup with a success status but a body that does not parse, is cut short, or is not sent as XML, all three tools fail with an error naming that calendar, and nothing is changed: what the calendar holds is unknown, so it is never read as not-found or as one copy fewer. `list_calendar_events` fails the same way on such an answer.
- **What a resource is NAMED does not affect whether it is visible** ([#191](https://github.com/JonathanGodley/fastmail-mcp/issues/191)): a `.ICS`, extensionless or bare-UUID resource is listed, read, updated and deleted like a `.ics` one.

## Start/end agreement

An event's `start` and `end` are only meaningful together, so both `create_calendar_event` and `update_calendar_event` check the pair that will actually be written and reject it if it doesn't hold up. Two rules:

1. **Same form.** Both must land in the same one of: date-only (`2026-03-20`), a time in a named zone (the zone each side is written in, see [Writing calendar times](#writing-calendar-times)), a UTC time, or a floating time with no zone. What you pass is converted first, so a plain `start` and a `Z` `end` are one form once both land in the event's zone; the rule bites on a date-only value beside a timed one, and on `update_calendar_event` against a stored side that stays in another form (a floating time can only arise there, on an event that is already floating). A mixed pair has no single duration — `DTSTART:20260320T093000` (no zone) beside `DTEND:20260320T093000Z` (UTC) is zero-length in UTC and ends ten hours before it starts in UTC+10, and renders differently for every attendee.
2. **`end` after `start`.** Equal values are rejected too; RFC 5545 §3.8.2.2 requires DTEND to be strictly later. For all-day events, remember DTEND is exclusive.

On `update_calendar_event` the comparison is against **the value it will sit beside** — the other one you passed, or the stored one you left alone. So changing only `start` is fine when it stays in the same form and still lands before the stored `end`, but **moving an event to a different day means passing both `start` and `end`.** A repeating event is different: it keeps its length, however stored (see [How a repeating event's length is stored](#how-a-repeating-events-length-is-stored)). An event stored with a `DURATION` instead of an end keeps it when you change only `start`, and a date-only `start` is then refused beside a `DURATION` with a time part (`PT1H`), which RFC 5545 §3.6.1 forbids; pass `end` as well, which replaces the `DURATION`.

Two `TZID`-bearing values in *different* zones — a flight that departs in one zone and lands in another — are a legal shape and are accepted, and **their order is judged on instants, not on their wall clocks** ([#140](https://github.com/JonathanGodley/fastmail-mcp/issues/140)). **This shape only ever arises on `update_calendar_event`**, editing a record that already holds it: `create_calendar_event` takes no per-value zone and writes both values in one zone. The text of a cross-zone pair says nothing about its order in either direction: Rome 10:00 to New York 08:00 the same day is a real four-hour flight and is written, while New York 07:00 to Rome 08:00 ends four hours before it starts and is rejected with the same "end after start" message as any other backwards pair. The one case that still stands down is a `TZID` this server cannot resolve at all — a vendor name such as `AUS Eastern Standard Time`, which real records do carry — because there is then no instant to compare and refusing would reject a record your account already holds. Both rejections are `InvalidParams` and name both values: a value you passed as you passed it, with the time it was read as on the configured zone's clock (and, for a clock its zone skips, the clock it was moved forward to), and a stored one as a read shows it, with the clock it is stored at where that differs.

## Accepted date spellings

`start` and `end` are read as strict ISO-8601: `2026-04-07`, `2026-04-07T14:00:00`, `2026-04-07T14:00:00Z`, or `2026-04-07T14:00:00+10:00`, whose offset may drop its colon (`+1000`); surrounding whitespace is trimmed. The time must be a real time of day, hours `00`-`23` and minutes and seconds `00`-`59`, so `24:00:00` is rejected here: RFC 5545 has no hour 24, so pass `00:00:00` on the next day instead. Anything else, such as `2026/04/07` or `April 7 2026`, is rejected as `InvalidParams` rather than guessed at, as is a day that does not exist in its month (`2026-02-31`, in either the date-only or the datetime form). A time outside years `0001`-`9999` is rejected too, whether written (`0000-06-01`) or reached on the clock of the zone it is written in (`9999-12-31T23:00:00-05:00` on an account whose zone is UTC). `create_calendar_event` and `update_calendar_event` apply the identical rule.

## Calendar text size limits

Every text field that ends up in the event (`title`, `description`, `location`, and each participant's `name` and `email`) is sent to Fastmail and stored in the event, so both `create_calendar_event` and `update_calendar_event` bound the size of what one call writes, up front:

| Bound | Limit |
| --- | --- |
| Any single field (`title`, `description`, `location`, participant `name`, participant `email`) | 64 KB |
| Number of `participants` | 500 |
| All of that text combined, in one call | 256 KB |

Oversized input is **rejected, never truncated**. The rejection is `InvalidParams` and names the offending field, its actual size and the limit, so one retry with a shorter value fixes it.

## Calendar window dates

`list_calendar_events`' `startDate` and `endDate` accept a date (`2027-03-01`) or a datetime (`2027-03-01T09:00:00`, `2027-03-01T09:00:00Z`, `2027-03-01T09:00:00+10:00`), with surrounding whitespace trimmed; an offset may drop its colon (`+1000`). They are a little looser than `create_calendar_event`'s `start`/`end` (see [Accepted date spellings](#accepted-date-spellings)): the seconds may be left out (`2027-03-01T09:00Z`), fractional seconds are accepted and dropped (`2027-03-01T09:00:00.5Z`), and the `Z` may be lowercase. `2027/03/01`, `"March 1 2027"` and a day its month does not have (`2027-02-30`) are all rejected naming the parameter, rather than guessed at or silently rolled into the next month — either would move the window off the days you asked about. **What a date-only value MEANS differs from the write tools**, and it is read in your timezone rather than UTC; both are covered below.

**Relative dates** ([#269](https://github.com/JonathanGodley/fastmail-mcp/issues/269)). `startDate` and `endDate` also take a date relative to today, and so do `search_emails`' `after`/`before` and `snooze_email`'s `until`:

| Form | Means |
| --- | --- |
| `today`, `yesterday`, `tomorrow` | that day |
| `7d`, `2w`, `3m`, `1y` (or `-7d`, …) | that many days, weeks, months or years **back** |
| `+7d`, `+2w`, `+3m`, `+1y` | that many **ahead** |

The count is a whole number from 0 to 9999, case is ignored, and nothing may sit inside the form: `7 d`, `7dd`, `+-7d` and `1.5d` are rejected. "Today" is the date it is now in your timezone, and the form names a **date**, which is then read exactly like a date-only value: local midnight for `startDate`, the whole day for `endDate`, midnight at its start for `after`, `before` and `until`. So `startDate: "7d", endDate: "today"` is the last seven days and today. A month or year step moves the calendar and clamps to the month's last day: a month back from 31 March is the last day of February. A form that lands outside the years 0001-9999 (`9999y`) is rejected. Each `search_emails` or `list_calendar_events` response that used one ends with a `Note:` line giving the instant every relative bound resolved to, in local time with its offset; for `endDate` it names the date first and then the exclusive end, as in `endDate "today" is 2026-12-18, the whole day (ending 2026-12-19T00:00:00+11:00)`, or without "the whole day" when that end was pulled back to the last instant this server can express. `until` must still be in the future, so snoozing needs a `+` form or `tomorrow`, which wakes at local midnight.

**A date is a LOCAL day.** `startDate: "2026-08-12"` means that calendar day where you are, not the UTC day. The zone is `FASTMAIL_TIMEZONE` (or `USER_CONFIG_FASTMAIL_TIMEZONE`), falling back to the zone this server runs in: the same single setting every email's `date` is rendered in (see [Configuration](configuration.md#configuration) for what a valid value is). Where the host zone is itself not a usable IANA name, dates fall back to UTC, with a one-time startup warning naming the rejected host zone. A datetime with **no** `Z` and **no** offset (`2026-08-12T09:00:00`) is local time too. A value carrying `Z` or a numeric offset means exactly the instant it names and is never re-read.

The window runs from `startDate` **inclusive** to `endDate` **exclusive**, and there is one deliberate asymmetry between them:

- A date-only **`startDate`** is local midnight at the start of that day.
- A date-only **`endDate`** covers the **whole of that day** — `2027-03-10` runs through to local midnight at the start of the 11th. So a single-day query is `startDate` and `endDate` on the *same* date. **This is deliberately the opposite of `create_calendar_event`'s date-only `end`**, which is exclusive at the *start* of that day (RFC 5545 DTEND, so a one-day event on April 1 takes `end: "2026-04-02"`).
- A **datetime** `endDate`, with a designator or without, is taken literally as the exclusive end — no day is added, because a wall clock names a time of day rather than a day.
- A day that a daylight-saving change makes 23 or 25 hours long is still covered end to end; the bound advances by a whole *local* day, not by a fixed 24 hours. Where the change happens *at midnight* (Santiago, Havana) the day's own first or last hour is one the clocks skipped — a skipped wall clock resolves **forward by the length of the gap**, so the window still covers every instant of the day that exists (that lands on the moment the clocks jumped to only for a wall clock at the very start of the gap, and past it otherwise). A wall clock the change makes happen twice resolves to the earlier of the two.
- The time of day has to exist: `2026-08-12T25:00:00`, `12:75:00` or `99:99:99` is rejected rather than rolled into another day, as `create_calendar_event` rejects them on a write. (`24:00:00` is accepted here as the end of the day, which is what ISO-8601 says it means, and read as midnight starting the next day. The write tools reject it, because RFC 5545 has no hour 24.)

A `startDate` that is not before the resulting `endDate` is rejected as `InvalidParams`, quoting the values you passed, the range they resolved to, and the zone they were read in. Two bounds that resolve to the *same* instant are rejected as a zero-length window and told so in those words, rather than being shown a range whose two ends print identically.

**Omitting one bound clamps the window to 31 days.** `startDate` alone runs a month forward from it, `endDate` alone a month back, and the response says which range it searched in a trailing `Note:`. A window whose bounds you name yourself is never clamped, however long it is - the span is yours to choose. A bound that resolves past the ends of the four-digit-year range — the invented half, or one you named, since the local-day rule resolves your value through a zone and an offset alone can push `9999-12-31` over — saturates at that edge rather than running past it. So `startDate: "9999-12-30"` on its own is answered rather than erroring on an unrepresentable date, and a saturated bound **you** named is disclosed in the same trailing `Note:`. (`endDate` alone runs the other way and cannot saturate at that end.) Where saturation collapses a one-sided window to zero length, the call is rejected as `InvalidParams` rather than answered with nothing.

## Calendar times: shown on your clock

Both read tools show every timed `start`/`end` as a plain local time on the account's configured zone's clock (see [Calendar window dates](#calendar-window-dates)): `2027-03-10T07:00:00`, no `Z`, no offset, whatever zone the event is stored in ([#257](https://github.com/JonathanGodley/fastmail-mcp/issues/257)). A date-only (all-day) value is shown as stored. You never compute an offset. There are three exceptions:

- A time in the **second pass** through the hour repeated when daylight saving ends carries its offset, because the plain time names the first pass: in Sydney on 2027-04-04, 02:30 happens twice, and the second is shown as `2027-04-04T02:30:00+10:00`. The first pass, and every other time, stays plain. Where an hour comes twice in the time zone a repeating event is stored in, whether or not it does on your clock, `list_calendar_events` shows an `end` in the second pass as the calendar server lists it: the server [gives it in the first](../fastmail-action-availability.md#an-occurrence-in-an-hour-that-comes-twice). The row then ends too early (an hour, where the clocks go back an hour), can end when it starts or before, and is put in a window or left out of it by its `start` and that early `end`. `get_calendar_event` with that `occurrence` gives the real `end`.
- A time whose local year would fall outside 0001-9999 is shown in UTC with `Z`.
- A series master stored in UTC, shown at its original date (a row carrying `recurrenceRule`, `unparsedRecurrenceRule` or `recurrenceDates`), keeps its UTC `start`, and a UTC `end` beside it, with `Z`: its rule repeats that UTC time, not a local one.

An event stored in the configured zone, in UTC or as all-day carries nothing more. The other cases add a field:

| A side is stored | What the row carries |
| --- | --- |
| In a named zone (`TZID=...`) other than the configured one | `native`: the event's own clock for that side, by the same rule in that zone |
| Floating: no `TZID` and no `Z` (RFC 5545 §3.3.5, a different instant for every reader) | `floating: true` for `start`, `endFloating: true` for an `end` floating beside a `start` that is not; the clock is shown as written, not converted |
| In a `TZID` this server cannot resolve, such as a Windows name (`AUS Eastern Standard Time`) | `unresolvedTimeZone` naming it: `start`, and `end` unless it is stored differently, are on **that** zone's clock, unconverted; `unresolvedEndTimeZone` when `end`'s unresolvable zone is another one |

One stored time is shown as a date instead. When a series is changed to all-day in the Fastmail web app, an occurrence that had been edited to a time of its own keeps a time with no zone, marked to be shown without it (`SHOW-WITHOUT-TIME`). Both read tools show it as all-day on that date, with no `floating` mark ([#146](https://github.com/JonathanGodley/fastmail-mcp/issues/146)). It lasts one day, or the days its length is stored in. A listing over less than a whole day can miss one, because the server looks for it at the stored time.

`native` is `{ timeZone, start, end, endTimeZone }` and holds only the sides stored in such a zone. `timeZone` names the zone of `native.start`, or of `native.end` when only the end is there; `endTimeZone` appears only when both sides are there in different zones, which is legal (a flight departing one zone and landing in another; see [Start/end agreement](#startend-agreement)). So on an account configured for `Australia/Sydney`, an event stored at `2027-03-10T09:00:00` in `Pacific/Auckland` reads:

```json
"start": "2027-03-10T07:00:00",
"end": "2027-03-10T08:00:00",
"native": { "timeZone": "Pacific/Auckland", "start": "2027-03-10T09:00:00", "end": "2027-03-10T10:00:00" }
```

A zone name is compared through its canonical spelling, so a stored alias of the configured zone counts as the configured zone. The name in `native` is the stored spelling.

`recurrenceId`, which names one occurrence of a series, follows the same rule, read in the frame its `RECURRENCE-ID` is written in: on the configured clock, a date-only value as stored, and a floating one as written. On `get_calendar_event`, one in a zone this server cannot resolve is shown as written too; a listed row shows the calendar server's own conversion of it. It is the value `get_calendar_event`, `update_calendar_event` and `delete_calendar_event` take as `occurrence` (see [Repeating events](#repeating-events-one-occurrence-at-a-time)).

`recurrenceDates`, the comma-joined values of a series' `RDATE` lines, reads each value in its own line's frame: one stored in a zone or in UTC is shown on the configured clock by the same rule, a date stays a date, each date-time end of a `PERIOD` is shown that way and a duration is kept, and a floating value, or one in a zone this server cannot resolve, keeps its own clock. The joined list does not say which frame a value came from, so a plain time in it may be a configured-zone time, a floating clock or a clock in a zone that could not be resolved.

A `DURATION`-computed `end` is the wall clock in `start`'s zone once the duration has run, per RFC 5545 §3.3.6: days and weeks keep the time of day, hours, minutes and seconds are elapsed time. So `PT6H` from 23:00 on the night clocks go forward ends at 06:00, not 05:00. It shares `start`'s zone, so where `start` has a `native` clock, so does that `end`, by the same rule (with its offset where it falls in the second pass of that zone's repeated hour). A floating `start`, or one whose zone this server cannot resolve, is plain clock arithmetic. An end that would fall outside years 0001-9999 is omitted, and so is that of an edited occurrence stored without its series where its start is a time that does not exist in UTC, in a time zone stored as `UTC`, `Etc/UTC` or `GMT`, or with no time zone.

Where the underlying value comes from: `list_calendar_events` always expands (there is no unwindowed call - see [Calendar window dates](#calendar-window-dates)), and expansion hands every timed *occurrence* back as a UTC instant with the stored zone stripped. So the listing re-reads the stored record of every timed event, in the same one-request-per-calendar read that settles whether it repeats (see [Repeating events](#repeating-events-one-occurrence-at-a-time)), and gives each row the frame of the stored block it came from: the edited occurrence that names it, else the `RDATE` value that produced it, else the series master. A listed row therefore carries `native` and `floating` as `get_calendar_event` would, with two differences, both the calendar server's conversion: an `end` stored floating beside a zoned `start` is read on the start's zone, with no `endFloating`; and a zone this server cannot resolve is named as `native: { "timeZone": ... }` with no clock, the times being the server's own conversion of it, rather than as `unresolvedTimeZone`. A floating time comes back from expansion as a UTC value whose clock is the floating clock ([measured](../../scripts/probes/calendar-window-frames.probe.mjs)), so it is shown, and judged against the window, at that clock in the configured zone. The same holds for a floating series' `recurrenceId`.

**Sorting.** `list_calendar_events`' result order compares instants, not the text of the dates, since a calendar mixes floating wall clocks, UTC instants and named zones. An event stored in a zone this server can resolve sorts in **that** zone; the account's configured zone is only the fallback, used for a genuinely floating `start` (there is no zone to sort it in, so your own clock is the least-wrong guess) and for a zone this server cannot resolve (a Windows name, passed through rather than rejected — see above).

### Repeat rules

Both read tools show a series' `RRULE` as `recurrenceRule`, written out for the reader rather than in RFC 5545 syntax ([#257](https://github.com/JonathanGodley/fastmail-mcp/issues/257)): `RRULE:FREQ=WEEKLY;INTERVAL=2;BYDAY=MO,-1FR;WKST=SU` reads

```json
"recurrenceRule": { "frequency": "weekly", "interval": 2, "byDay": ["monday", "last friday"], "firstDayOfWeek": "sunday" }
```

- `frequency` is the `FREQ` word in lowercase.
- `byDay` names each weekday in full, with its ordinal where the rule gives one: `1st monday`, `2nd monday`, `last friday`, `2nd-last friday`.
- `byMonth` names each month, a leap month (RFC 7529) as `march (leap)`. Under an `rscale` other than `gregorian` the months are that calendar's, so they are numbered instead, up to 13: `["13", "5 (leap)"]`.
- `byMonthDay`, `byYearDay`, `byWeekNo`, `byHour`, `byMinute`, `bySecond` and `bySetPosition` are lists of numbers, a negative one counting from the end; `count` is a number.
- `until` is shown like `start`: an instant on the configured zone's clock, a date as a date, a floating time as written. On an all-day series it is always the stored date, whatever time is stored with it.
- `rscale` and `skip` (RFC 7529) are in lowercase.
- `interval` 1 and `firstDayOfWeek` monday are the defaults and are left out; every other field appears only when the rule states it.

A rule this server cannot carry whole (a part RFC 5545 and RFC 7529 do not define, a value outside its range, a part given twice, no `FREQ`, or both `COUNT` and `UNTIL`) comes back as stored, in `unparsedRecurrenceRule`, with no `recurrenceRule`. The row is still a series: `isRecurring` is set, and the listing's window filter keeps it as it keeps any series master.

### Making a repeating event

`create_calendar_event` takes `recurrenceRule` in the same shape, for the rules the Fastmail web app's repeat menu can make ([#146](https://github.com/JonathanGodley/fastmail-mcp/issues/146)):

- `frequency` (required): `daily`, `weekly`, `monthly` or `yearly`. On its own, a weekly rule repeats on the start's weekday and a monthly one on its day of the month. A month or year without the start's date (the 31st, 29 February) has no occurrence.
- `interval`: every how many days, weeks, months or years. On a weekly rule a week runs Monday to Sunday.
- `byDay`: on a weekly rule, the weekdays by name; on a monthly rule, one weekday from `1st` to `5th` or `last`, such as `2nd tuesday`; a month with no 5th one has no occurrence. It must include the day `start` falls on in the event's zone, and is refused on a daily or yearly rule.
- `count` (occurrences, the first included) or `until`, never both; with neither, the series has no end. `until` as a date includes that whole day in the event's zone. As a time with no `Z`/offset it is on the configured zone's clock, whatever `timeZone` says, because that is how a read shows it; the spellings are those `start` takes. A floating series has a clock of its own: an `until` with no `Z`/offset is on that clock, and one with either is refused. An all-day series takes a date only.

Any other part, `firstDayOfWeek` and `byMonth` included, is refused by name, so the rule of a series made elsewhere cannot always be passed back. A rule read from a series made here can be, and stores the same rule. The whole object may also be sent as a JSON string.

What is stored is what the web app stores for the same choice ([measured](../fastmail-action-availability.md#authoring-the-rest-of-the-repeat-menu)). Every occurrence keeps the start's clock time in the event's zone across daylight saving. So a start in an hour the clocks skip is stored as given, where a single event's is moved forward: a weekly 02:30 made on a morning that goes from 02:00 to 03:00 falls at 03:30 that day and at 02:30 after it. The response and the approval prompt give when it really falls, and `end` is judged by that: 03:30 is refused as not after the start, and 04:30 makes every occurrence one hour long. A skipped start read in one zone and stored in another is refused, since no clock there is the one given; the error names the zone to pass it in. An end in a skipped hour is refused, and so is a start in the second pass of an hour the clocks repeat, where a single event is written in UTC (see [Writing calendar times](#writing-calendar-times)). An end in that second pass is taken, with its offset. A series with an end more than 36,600 days (about 100 years) after its start, or past the year 9999, is refused. The time zone definition of a series with no end has no end either; where the zone's clock changes follow no single yearly rule (Africa/Cairo), or the series starts before its current one took hold (New York from January 2005), it lists a century of changes instead.

A floating series (`timeZone: "floating"`) has no zone and no time zone definition, and daylight saving neither skips nor repeats any of its hours. Its `until` is stored as a clock of the series with a `Z`, the last second of the day for a date, as the web app stores it; the reads show it on the series' own clock, not converted.

#### How a repeating event's length is stored

A repeating event is stored as a start and a length (`DURATION`), never an end, as the web app stores it. The length is the time that passes from `start` to `end`: hours, minutes and seconds (`PT5H`, `PT2H30M`), or whole days for an all-day event (`P1D`). A timed length of a day or more stays in hours (`PT24H`), as in the web app ([measured](../fastmail-action-availability.md#lengths-and-hours-the-clocks-skip-or-repeat) for 26 hours), since `P1D` is a calendar day of 23 or 25 hours across a daylight-saving change.

- Every occurrence lasts that long. Where the first one runs across a daylight-saving change, or starts at a time daylight saving skips, the others can end at another clock time than the one you gave; the response says so and gives the length.
- Changing `start` alone keeps the length, and changing `end` alone sets it from the stored start. For one occurrence, a `start` alone that turns a timed event into an all-day one, or the reverse, is refused: pass `end` as well.
- Only a block whose own times change is rewritten this way. A stored end or length stays as it is on every other change, and an unchanged length keeps its spelling.
- A stored end or length that is blank, is not a time or a length at all, or is on a day or at a time that does not exist (30 February, 25:00) gives no length, and none is made up from it. A call on a repeating event that needs it is refused until the call gives the times the error names: a new `start` alone, a new rule, and, for an end, any change from one occurrence on that gives no times. So is making an event repeat. An `end` alone is refused beside one on a series, since nothing then says which occurrence it is for: pass `start` with it.
  - A `start` alone that makes a timed series all-day, or the reverse, needs no length, and is taken: each occurrence becomes one day long, or one hour.
  - Other changes leave it as it is stored. A new series made from one occurrence on gets the length that cannot be read too, and so does a block added for one occurrence; where it is the end that cannot be read, that block gets the end the calendar server lists.
- Where several lengths are stored and all can be read, the first counts. A new start or rule for a series, a new start for one occurrence, and making an event repeat keep that one and drop the others. An event that does not repeat keeps them all when its start changes, and so does an edited occurrence that moves with its series.
- An end stored in another zone than the start (UTC counts as one) does not fit in a length. A call that changes one side of such an event is refused, naming both zones, and so is making it repeat; passing both `start` and `end` puts both in one zone.
- An all-day occurrence stored as [a time with no zone](#calendar-times-shown-on-your-clock) keeps that form until a call gives it other dates than the ones shown; it is then stored as dates and whole days. `start` alone keeps the days it is shown to last.
- A date beside a time (a start that is a date and an end that is a time, or the reverse, as another client can store) gives no length. A call that would need one is refused. Passing both `start` and `end` mends an event that does not repeat, a series (with `series: true`) or an occurrence already edited; an occurrence not yet edited cannot be changed until its series is mended.

## Writing calendar times

`create_calendar_event` and `update_calendar_event` never write an offset, and neither asks you to compute one. Each value is read, then written:

- **Read.** A `start`/`end` with `Z` or an offset names its own instant. One with neither is a wall clock, read in `timeZone` when you pass it and otherwise in the account's configured zone, the same clock every read shows. A date-only value is a date.
- **Written.** The instant is written on the clock of the zone the side lands in, under that zone's name. On create that zone is `timeZone`, or else the configured zone. On update it is the zone the event already has (see below).

`timeZone` only **qualifies** a designator-less `start`/`end` — the one shape with no zone of its own already. It cannot combine with a value that carries `Z`/an offset, or with a date-only value, since both already name themselves; either combination is rejected as `InvalidParams`, naming which argument to drop.

**Clocks a zone skips or repeats.** A wall clock in the hour skipped when daylight saving starts is moved forward by the gap: `02:30` in `Australia/Sydney` on that morning is written as `03:30`. The start of a repeating event, or of one occurrence, is [stored as given](#making-a-repeating-event) instead. A wall clock in the hour repeated when daylight saving ends is read as its first pass. A `Z`/offset value whose instant is the second pass has no clock of its own in that zone, so it is written in UTC when both values end up in UTC, and refused beside a wall clock.

**A `TZID` is never written alone**: every timed write carries a `VTIMEZONE` for each zone it references, generated from Node's own ICU data, within bounds the tool descriptions state ([#166](https://github.com/JonathanGodley/fastmail-mcp/issues/166)); see [docs/conventions.md](../conventions.md).

**`timeZone` must contain a region-qualifying slash** (`Continent/City`), with exactly one exception: `"UTC"` itself, matched case-insensitively. A bare abbreviation or alias - `"EST"`, `"NZ"`, `"PST"`, `"MST"`, `"GMT"`, `"Zulu"` and others like them - is rejected even though each one resolves to a real zone, because the resolution is ambiguous: `"EST"` names a fixed-offset zone with no daylight saving, **not** US Eastern, and the others are exactly as easy to misread. Write `"Pacific/Auckland"` rather than `"NZ"`, `"America/New_York"` rather than `"EST"`. There is no safe-list of "harmless" abbreviations - the rule is the same for all of them.

**An `Etc/GMT` name is accepted, and its sign is inverted.** `"Etc/GMT+10"` and `"Etc/GMT-5"` are real IANA zones, so `timeZone` and `FASTMAIL_TIMEZONE` take them, but they follow the POSIX convention: `Etc/GMT+10` is **UTC-10:00** and `Etc/GMT-10` is **UTC+10:00**. Wherever this server shows one - a write confirmation (`written in zone "Etc/GMT+10" (UTC-10:00; the Etc/GMT sign is inverted)`), a start/end refusal, a date message naming the configured zone, the configured zone in the tool descriptions - the real offset is shown beside it. On a read, `native.timeZone`/`native.endTimeZone` stay the bare zone name, so you can pass it back, and the response ends with a `Note:` line giving each such zone's real offset.

`timeZone` accepts a leading `/` on a TZID (RFC 5545 §3.2.19 - a zone registered by its own creator rather than plain IANA form): it's accepted and stripped for you, then checked against the slash rule above. What actually gets written is `timeZone`'s **canonical IANA spelling**, which can differ in case, or via a link, from what you passed - `"us/pacific"` is written as `"America/Los_Angeles"`, and `"AUSTRALIA/SYDNEY"` as `"Australia/Sydney"`. A non-IANA name a read can hand back - a Windows zone id such as `"AUS Eastern Standard Time"`, from an external invite - is rejected by `timeZone`; there is nothing to canonicalise it against. Such an event cannot have a new time written into that zone either: see below.

**Where each tool writes:**

- **`create_calendar_event`**: both values in `timeZone`, or else in the account's configured zone (see [Calendar window dates](#calendar-window-dates)), so a `start` and `end` always land in one concrete zone.
- **`update_calendar_event`**: a new value is written in the zone the event already has, whether you passed a wall clock or a `Z`/offset time. An event stored at 09:00 `Pacific/Auckland`, moved to `"06:00"` on an `Australia/Sydney` account, is written as 08:00 `Pacific/Auckland`; `"06:00"` with `timeZone: "Pacific/Auckland"` is written as 06:00 there. With **both** `start` and `end`, `timeZone` re-zones the event into it; with only **one**, it says only how to read that value. Three kinds of stored event differ:
  - **Stored in UTC.** A value passed for a UTC side is written in the configured zone, or, where the side you left alone is stored in a named zone, in that zone; if that zone is one this server cannot resolve, the update is refused. On an event that does not repeat, or is being made to, a UTC side you left alone is rewritten to the same instant on the clock the side you passed was written on, so the pair stays in one form and one zone; if that instant is in that zone's repeated hour on its second pass, both stay in UTC.
  - **Floating** (no zone). A wall clock stays floating: as given, or, with `timeZone`, as the configured zone's clock of the instant it names. A `Z`/offset value is written in the configured zone, on an event that does not repeat; a series, or one occurrence of it that has no zone of its own, refuses one. So does such an occurrence with `timeZone`, while `timeZone` with both times [puts the whole series in that zone](#putting-a-series-in-another-time-zone).
  - **A zone this server cannot use.** A stored `TZID` it cannot resolve (a Windows zone id such as `AUS Eastern Standard Time`) has no clock to convert into, and a stored `DTSTART` or `DTEND` that is malformed (a quote in its parameters that does not open or close a value, whitespace beside a parameter name such as `TZID =Europe/Paris`, a line with no value, or a control character in its `TZID`) cannot be read reliably. Either way an update that would write into it is refused as `InvalidParams`, naming that property, and so is one that leaves a malformed side alone beside a new value, since its zone cannot be read to order the pair. Pass **both** `start` and `end` with no `Z` or offset and with `timeZone`, or both date-only. An unquoted `TZID` containing a comma (`Eastern Time (US & Canada), Bogota`) or a quoted Outlook-style one is not malformed in this sense, but the update is still refused unless the name resolves to a zone.

**`timeZone` is rejected outright** (never silently ignored) in these cases, each naming the argument to drop:

- `null`, an empty string, or a whitespace-only string. A read marks a floating event `floating: true` rather than naming a zone. A new one is made with `timeZone: "floating"` (below); on `update_calendar_event`, pass no `timeZone` to leave a floating event floating.
- On `update_calendar_event`, `"floating"` on an event stored in a zone or in UTC, or all-day: this server does not take the time zone off an event. On an event already floating it changes nothing.
- On `update_calendar_event`, `timeZone` with **neither** `start` nor `end` supplied — it has nothing to qualify. To re-zone an event, pass both `start` and `end` alongside `timeZone`, as clock times in that zone: a read shows times on the configured zone's clock, so re-sending them unchanged would move the event wherever the two zones differ.

**`create_calendar_event` with `timeZone: "floating"`** writes a plain `start` and `end` with no zone, for an event that does not repeat and for a series alike ([#146](https://github.com/JonathanGodley/fastmail-mcp/issues/146)). Such an event is at that clock time wherever it is read. The word is matched in any case, and is refused beside a date-only value or one with `Z`/an offset, like any other `timeZone`.

**The response gives what was actually written**: for each side written, its time as `get_calendar_event` would show it, on the configured zone's clock, followed by where it was written: a zone name (and the clock written there, where that zone is not the configured one), `UTC`, floating, or all-day. For example, ` Start 2027-03-17T09:00:00 (written in zone "Australia/Sydney"); end 2027-03-17T10:00:00 (written in zone "Pacific/Auckland" as 2027-03-17T12:00:00).`

## Busy and free: an all-day event is free, a timed event busy

The caller-facing values are **`busy`** and **`free`** — what the `transparency` parameter takes on `create_calendar_event` and `update_calendar_event`, and what the `transparency` field reports on a read. (iCalendar stores this as `TRANSP:OPAQUE`/`TRANSP:TRANSPARENT`; those spellings are not accepted as parameter values.)

**On create the default follows the event’s frame, matching the Fastmail client**: an all-day event is created **free**, a timed event **busy** ([#195](https://github.com/JonathanGodley/fastmail-mcp/issues/195), measurements in [docs/fastmail-action-availability.md](../fastmail-action-availability.md)). Pass `transparency` to override that on either frame ([#194](https://github.com/JonathanGodley/fastmail-mcp/issues/194)) — `"busy"` for an all-day event that should block the whole day, `"free"` for a timed one you stay available during.

**`update_calendar_event` changes free/busy only when you ask it to.** `transparency` sets or replaces the value; `clearFields: ["transparency"]` removes the property, which leaves the event reading as busy without saying so; on a repeating event that already reads as busy it changes nothing. Omit both and the stored value survives everything else the call does — **including a change of frame, in either direction**, except on [a whole series](#making-a-series-all-day-or-timed), where the web app's default for the new kind is written. An all-day event you convert to a meeting stays marked free, and a timed event you convert to all-day keeps whatever it had, so pass `transparency` alongside the new dates when the converted event should read differently.

## Reminders

`create_calendar_event` and `update_calendar_event` take `reminders`, and `get_calendar_event` shows them ([#200](https://github.com/JonathanGodley/fastmail-mcp/issues/200)). `list_calendar_events` rows never carry them.

A reminder is written the way the Fastmail web app asks for one, in one of two forms. The form for the other kind of event is refused, naming the right one.

**On a timed event, one reminder is `{ amount, unit, when?, action?, relativeTo? }`.**

- `amount` is a whole number of `unit`, which is `"minutes"`, `"hours"`, `"days"` or `"weeks"`. `amount: 0` is a reminder at the start itself.
- `when` is `"before"` (the default) or `"after"`. `{ amount: 30, unit: "minutes" }` is 30 minutes before the start.
- A whole number of days is stored as days however it is given, as the Fastmail web app stores it: `{ amount: 24, unit: "hours" }` and `{ amount: 1, unit: "days" }` are the same reminder, which on a 2pm meeting fires at 2pm the day before. Across a daylight-saving change that is 23 or 25 hours earlier.
- `relativeTo: "end"` counts from the event's end instead: with `when: "after"`, after it ends.

**On an all-day event, one reminder is `{ daysBefore, at, action? }`**, both required.

- `daysBefore` is a whole number of days before the day the event starts; `0` is that day.
- `at` is a 24-hour clock time on that day: `{ daysBefore: 1, at: "09:00" }` is 9am the day before.
- A time after the day the event starts, and one counted from its end, cannot be set.
- `at` is the real time the reminder goes off also where an all-day occurrence is stored as [a time with no zone](#calendar-times-shown-on-your-clock), from which its stored offset counts. New dates for that occurrence keep the day and time of each reminder set on it that counts from its start; one counted from its end stays as stored. That the server counts from the stored time is taken from its source, not measured.

**In both forms**, `action` is `"display"` (a notification on your devices, the default) or `"email"`. An email reminder is mailed by the server to this account's own CalDAV login at that time, with no `send_draft` call; it cannot be addressed to anyone else. A reminder at a fixed date and time cannot be set.

At most 20 reminders are accepted in one call. Any other key in an entry is refused by name, and so is `trigger`, which only an entry read as `unsupported` carries.

**On create, leaving `reminders` out makes the event follow its calendar's default reminders**, if the calendar has any, as an event made in the Fastmail client does. `reminders: []` makes an event with none, and a list makes an event with exactly those.

**On a read**, `reminders` lists each stored reminder in the form for the event's kind, in the largest unit that divides it (a stored 90 minutes reads as `{ amount: 90, unit: "minutes", when: "before" }`, a stored 48 hours as 2 days), with two marks:

- `default: true`: the server supplies this reminder from the calendar's defaults. `usesDefaultReminders: true` on the event says it follows those defaults, which may be none, so the flag can appear with no `reminders` at all.
- `unsupported: true`: a reminder this server cannot write, shown with its stored `action` and, as `trigger`, its stored offset. That is one neither form can say (a part of a minute; on an all-day event, a time after the day or one counted from the end), one at a fixed time, one that repeats, one with a sound or another action, an email reminder to any address other than this account's login, one carrying a property this server does not know, or one with a malformed line (whitespace beside a property or parameter name, or beside a parameter of its offset).

**On update, `reminders` is the whole list.** Read the event, change the list, and pass it back. `default` is accepted and ignored. `unsupported` is not ignored: an entry carrying it stands for the stored reminder it was shown on, and is refused when it matches none, and the same entry without the mark is refused for its `trigger`. A call that also changes the event between all-day and timed is refused: make that change first, read the event again, then pass `reminders`. With `series: true` it is taken, and [replaces every reminder](#making-a-series-all-day-or-timed).

- A reminder that stays keeps everything stored on it. Two entries are the same reminder when they are the same offset (60 minutes and 1 hour, 14 days and 2 weeks, 24 hours and 1 day), with the same `action` and `relativeTo`. Changing a reminder's time or action is therefore a removal and an addition.
- A call that only adds needs nothing else.
- A call that would **remove** a stored reminder is refused unless `replaceReminders: true` is passed. The refusal lists the reminders that would go, in the shape above, and changes nothing. With the flag, the response carries a second item, `{"removedReminders": [...]}`, holding each removed reminder as it was stored.
- `reminders: []` with the flag removes every reminder this server can write.
- A reminder shown as `unsupported` is never removed here and need not be passed; when the update removes other reminders, the response says how many were kept. Remove one in Fastmail.
- Leaving `reminders` out leaves the stored reminders alone. `replaceReminders` without `reminders` is refused.

**Changing the reminders of an event that follows its calendar's defaults ends that.** The server stops supplying the defaults to that event, its reminders become the ones stored on it, and the response says so. Nothing here puts an event back on its calendar's defaults except [making a whole series all-day or timed](#making-a-series-all-day-or-timed); otherwise do that in Fastmail. On a repeating event this is judged for each event block by itself: a change to one occurrence ends the defaults for that occurrence alone, and one with `series: true` for the series and for each edited occurrence that takes the new reminders. A list equal to the reminders already there changes nothing, and neither does a change to other fields.

A reminder change leaves `SEQUENCE` alone on an event that does not repeat; on a repeating one see [The number and the stamps](#the-number-and-the-stamps). On an event with guests it is still an update, so `notify` applies as for any other; whether Fastmail mails guests when this server changes reminders alone is not measured, and `notify: false` rules it out. On a repeating event such a change, of the whole series or one occurrence, is always sent with scheduling off, since the web app's own [mailed no one that was seen](../fastmail-action-availability.md#a-series-with-guests); one made with `fromOccurrence` splits the series, which mails the guests of both.

## One `eventId` can name more than one record

An id is unique inside **one calendar**, not across the account, so two calendars can hold the same id. The three tools answer that differently, and the split is deliberate ([#101](https://github.com/JonathanGodley/fastmail-mcp/issues/101)).

- **`update_calendar_event`, `delete_calendar_event` and `respond_to_calendar_event` refuse it.** The error names every copy - the calendar it sits in and its own resource `url` - and nothing is written or destroyed. A copy that did not come back whole is not counted here: the writes refuse it on its own first (see above).
- **`get_calendar_event` answers, and discloses.** It returns the **first** copy in the lookup's stated order - the copy you addressed if you passed a url, otherwise the first found in discovery order. It adds an `otherCopies` array naming each other copy's calendar and `url`, and carries a trailing `Note:` line saying how many records the id names and what the two write tools will do with it.

**The way through is the `url`.** Every one of these tools accepts a resource `url` wherever it accepts an id, and a url **addresses** exactly one record: it is matched against this account's discovered collections and resolves to a single resource. Where an id is ambiguous, that is what tells the copies apart and what gets a write through.

**The one exception: a url that is also another record's id.** Both forms are always tried, so a record whose id literally spells another record's `url` puts two records in one result. `get_calendar_event` returns the record the url actually resolved to - the one you addressed - first, and lists the other in `otherCopies`. The write tools refuse, and `get_calendar_event`'s trailing `Note:` says so: `list_calendar_events` shows the other record's id as that very url, so a caller passing it back may mean either. The refusal names both records' urls and quotes the addressed record's own id. Pass that id to act on the record at the url, or the other record's url to act on the other. Where that id would not reach the record alone - its id is that same url, its id is another resource's url, another record shares it, or a record matched to it did not come back whole - the refusal offers no id and says so. A record at the url with no id is not whole, so the writes refuse it as above instead. A url-shaped id with no resource at that address addresses nothing and is looked up as an id like any other.

**The accepted consequence.** Whoever sends this account an invitation chooses the id it arrives under, so a stranger who knows an event's id can freeze its writes by minting a duplicate in a calendar you share with them.

The ambiguity refusal is raised **before** the repeating-event refusal below.

## Repeating events: one occurrence at a time

A repeating event has one id for all its occurrences, so `update_calendar_event`, `delete_calendar_event` and `respond_to_calendar_event` need to be told which part a call is for: `occurrence` for one occurrence, `fromOccurrence` for [one and every later one](#changing-or-deleting-one-occurrence-and-every-later-one) (not for an answer), or `series: true` for [every occurrence](#changing-or-deleting-a-whole-series). None of them, or more than one, is refused with nothing written, and the error says which would work on that series and why the others would not. Any of them on an event that does not repeat is refused too. `get_calendar_event` is read-only: it returns the series on the bare id and one occurrence's own content with `occurrence`.

**What counts as repeating** is read off the stored record, not off the row you passed, and any one of four markers is enough: an `RRULE`; an `RDATE`, which is how a series **lists** its occurrences instead of stating a rule ([#162](https://github.com/JonathanGodley/fastmail-mcp/issues/162)); more than one `VEVENT` in the record, since one CalDAV resource holds one id; or a `RECURRENCE-ID` on any block, which makes that block an edited occurrence. The test fails **closed**.

**A record stored in a malformed form** is refused by `update_calendar_event`, `delete_calendar_event` and `respond_to_calendar_event` whether it repeats or not, before the repeating-event checks, because such a layout can hide a repeat rule or an attendee from those checks ([#237](https://github.com/JonathanGodley/fastmail-mcp/issues/237)).

The read tools still list and return such an event, read block by block, so its repeat, its attendees or its free/busy may be missing. They mark it `malformedStructure: true` and add one trailing `Note:` saying its data is not well formed, which covers every such record and also a record with no `VCALENDAR` wrapper or a component left open. `get_calendar_event` checks the stored record. `list_calendar_events` checks the data it listed, which is the server's expansion, and also the stored record, which it re-reads. A component marker split across a folded line is refused by the writes but not marked by the reads: the writes refuse every such fold, legal ones included, while the reads unfold first and mark only a structure that is not well formed once unfolded. And a `BEGIN:VEVENT` line legally folded is unfolded by the structure check but not by the block reader, which reads physical lines: an override stored that way is not read as a block and the record is not marked, so a repeating event can show as one that does not repeat.

**A record whose event data this server could not read is listed, marked `unreadable: true`** ([#239](https://github.com/JonathanGodley/fastmail-mcp/issues/239)). `list_calendar_events` gives it the `"Untitled"` row carrying only its `id` and `url`, and adds one trailing `Note:`: its title, times, free/busy and whether it repeats are unknown. The calendar server returns such a record when its `calendar-data` failed, came back empty, or came back as something other than text, and a retry may then read it. Three layouts give the same row on every read, so a retry does not help them: `calendar-data` split across two CDATA sections, which a server can send for an event whose own text contains `]]>` (so such an invitation lists as `unreadable`, and update and delete refuse it), `calendar-data` mixing plain text with a CDATA section, and a record whose only `BEGIN:VEVENT` line is legally folded, which the block reader above does not unfold.

`create_calendar_event` can make a repeating event (see [Making a repeating event](#making-a-repeating-event)). `update_calendar_event` can also make a stored event repeat (see [Changing or deleting a whole series](#changing-or-deleting-a-whole-series)). For answering one, see [Answering an invitation](#answering-an-invitation).

### Changing or reading one occurrence

`update_calendar_event` with `occurrence` changes **one** occurrence and leaves the rest as they are ([#146](https://github.com/JonathanGodley/fastmail-mcp/issues/146)). `eventId` and `occurrence` are given as for [Deleting one occurrence](#deleting-one-occurrence). It takes `title`, `description`, `location`, `start`, `end` (with `timeZone`), `participants`, `transparency`, `reminders` and `clearFields`; `start` and `end` are that occurrence's own new times. What it mails is in [Repeating events with guests](#repeating-events-with-guests).

What is stored has the shape the web app stores ([measured](../fastmail-action-availability.md#editing-one-occurrence-of-a-series)): an event block of its own for the occurrence, copied whole from the series without the repeat rule and the exclusions, naming the occurrence's original start in `RECURRENCE-ID`, with the change applied, a new `start` or `end` as [a start and a length](#how-a-repeating-events-length-is-stored). An occurrence that already has a block has that block patched. `SEQUENCE` and the timestamps are in [The number and the stamps](#the-number-and-the-stamps). Time zone definitions are touched only when the occurrence's times change: one that runs out, or that starts after a time now in the record, is then regenerated to cover every block, and one nothing uses is removed.

The calendar server's own expansion of the series is read around the occurrence, both where it is and where it goes, before the write, to show that the occurrence exists, and again after it. What that check compares is this, and it is not the whole series:

- The occurrence: its title, description, location, free/busy, start, end and reminders. Neither its `SEQUENCE` nor a timestamp counts, since a write may move neither. Where any part of the change is one the expansion cannot show (a time zone, the guests, or space around a text), the stored record is read and compared as well. The end of any occurrence, this one or another, that is in the second pass of an hour the clocks repeat is taken from the stored record, since the expansion [gives it in the first](../fastmail-action-availability.md#an-occurrence-in-an-hour-that-comes-twice). On a block that follows the calendar's default reminders, the alarms marked as defaults are the server's own and are not compared; that the block still follows them is.
- Every other occurrence that falls within 14 hours of where it was, where the series had it, or where it went: the same fields, against the reading before the write. An occurrence outside those windows is not looked at, so a change to one there goes unseen.

When the check fails, the stored record is put back as it was and the call fails saying so, unless the write [may have mailed the guests](#repeating-events-with-guests). That is done only while the record is still what this write stored: on the etag the server gave the write, or, where it gave none, after reading the record and its etag together and finding this write's own text. Two things the server rewrites by itself are left out of that comparison, on a block that follows the calendar's default reminders: the alarms marked as defaults (but for their being dismissed, which is someone's change), and the tag on the line that says it follows them. If anything else has written since, or the server altered the text in any other way, nothing is put back. The record is then read once more, and counts as put back only when it holds the earlier text.

Two results are neither a success nor an error. Either of them, or an error raised once the write was sent, carries the whole record from before it, raw, as `previousICalendar`; a success does not. `Not as asked:` means the write was stored, read wrongly and was not put back, or not shown to be. `Not confirmed:` means the check could not be made, or the write got an error or no answer and the series then reads neither as asked nor as it did before; nothing is undone. After an error, a refusal such as a 412 included, a series that reads as asked is a success: a request sent twice on its way can be stored the first time and refused the second. One that reads as before is an error, which says that the write may still land unless the server refused it.

Refused, with nothing written:

- `occurrence` on an event that does not repeat, a value that is not an occurrence the calendar server lists for the series, which includes a deleted one, and an occurrence away from the series' own start time of day, or in the second pass through an hour the clocks repeat. An occurrence the clocks skip is at the series' time: name it by the later time the listing shows, and what is stored for it uses the series' own clock.
- A series with another person's organizer line anywhere in the record, except for what [Repeating invitations](#repeating-invitations) allows, more than one organizer on a block, or attendees but no organizer (even if the only one is you).
- A series whose stored `SEQUENCE` is not a whole number that can go up by one within the format's range (2147483647), even where the change would not raise it.
- A new start another occurrence of the series already has, and a change to an occurrence hidden behind another, only where the hidden one is unedited and the repeat rule is one create could not make (see [Two occurrences at one start](#two-occurrences-at-one-start)).
- A series that is not one master carrying the record's only `RRULE` (plus edited occurrences), or that has an `RDATE` or an `EXRULE`, a time zone this server cannot resolve, a start of its own that cannot be read (one on a day or at a time that does not exist included), or an edited occurrence whose `RECURRENCE-ID` cannot be read, carries `RANGE` or is stored twice.
- On a floating series, an `occurrence` with `Z` or an offset, and a new time with either, or `timeZone`, for an occurrence whose own start has no zone. Its occurrences are matched, stored and shown on the series' own clock.
- A new `start` with no `end` where [the stored end or length cannot be read](#how-a-repeating-events-length-is-stored): the occurrence's own, or the series' where it has not been edited.
- An edited occurrence whose own start cannot be read, which goes by how that start is stored. `get_calendar_event`, `delete_calendar_event`, an answer to it and a call from it on refuse it too. It is one of these:
  - Not a time at all, or in a time zone this server cannot resolve.
  - A date that does not exist.
  - A time that does not exist, in UTC, in a time zone stored as `UTC`, `Etc/UTC` or `GMT`, or with no time zone, [the time the web app can leave on an all-day occurrence](#calendar-times-shown-on-your-clock) included.
- A new end in an hour the clocks skip, a new start in the second pass of one they repeat, and a new start the clocks skip in one zone that is stored in another, as on [making a series](#making-a-repeating-event).

An edited occurrence can be stored at a time that does not exist, such as 30 February at 9:00 or 25:00. Where that time is in a named time zone this server can resolve, other than `UTC`, `Etc/UTC` and `GMT`, the calendar server [lists it at the time that counts on to](../fastmail-action-availability.md#stored-times-that-do-not-exist), 2 March at 9:00 or 1:00 the next day, and every call here takes it to start then: an `end` alone that is not after that time is refused. `get_calendar_event` still gives its `start` as stored, and a change that passes no times leaves it stored so.

An occurrence can be stored on floating time in a series that is not, as the web app stores one given "Floating time" by itself ([#337](https://github.com/JonathanGodley/fastmail-mcp/issues/337)). Its row has `floating: true` and its own clock beside the `recurrenceId` the series gave it, and every call here takes it like any other edited occurrence, a preview giving its own clock. A time passed for it with no `timeZone` stays floating; `start`, `end` and `timeZone` together give it a zone again. Where its clock is the one the series gave it, the calendar server lists the series' own occurrence [beside it](../fastmail-action-availability.md#one-occurrence-on-floating-time), and this server leaves that one out. A start stored with an empty time zone (`TZID=`) is taken to be on floating time; how Fastmail stores or lists one has not been measured.

Every update of a stored repeating event sends the request header `X-Cyrus-rewrite-usedefaultalerts: F`, without which the server ends the default reminders on every block when one block's reminders change ([measured](../fastmail-action-availability.md#one-occurrences-reminder-and-the-default-reminders)). This server ends them itself, on the changed blocks. On a series you own it removes the `X-JMAP-USEDEFAULTALERTS` line, from the series' own block and from an edited occurrence's, as the web app does. On the one event left when the repeat is taken off, on a series given a list of reminders as it changes between all-day and timed (its edited occurrences too), and on an invitation you received, it writes the line as `FALSE`; what the web app stores there has not been measured. A default reminder the new list keeps stays as stored. The result says when what was changed had been following the defaults.

`get_calendar_event` with `occurrence` takes the same values and returns that occurrence's own content: its block where it has one, and the series' otherwise, with its own `start` and `end`. It refuses an occurrence the calendar server does not list, a series refused above for its rule, dates or time zone, and an occurrence hidden behind another at the same start that cannot be worked out (below), but reads one with guests or organised by someone else, and an occurrence at any time of day.

### Two occurrences at one start

An occurrence can be moved to a start another occurrence has, as in the web app: `update_calendar_event` stores its new start and says that another occurrence starts then too. The calendar server's expansion lists only one occurrence at any instant ([measured](../fastmail-action-availability.md#two-occurrences-at-one-start)), so this server adds the other from the stored record ([#146](https://github.com/JonathanGodley/fastmail-mcp/issues/146)): from its own block where it was edited, otherwise from the repeat rule. `list_calendar_events` gives both rows, `get_calendar_event` reads either, `update_calendar_event` changes either and `delete_calendar_event` deletes either, each by its `recurrenceId`.

- Starts are compared as the server compares them. A date counts as midnight UTC, so an all-day occurrence shares a start with one at 11:00 in Sydney in January, and a time with no zone counts as that time in UTC. That includes the time the web app can leave on an all-day occurrence, which its row does not show: one left at any time but midnight does not share a start with an all-day one on the same date.
- An occurrence [on floating time in a series that is not](#changing-or-reading-one-occurrence) is said to share a start with another where a listing shows the two at one clock. The server still counts its clock as UTC, so one of two that start at different times can be hidden, and is added from the stored record in the same way.
- An edited occurrence moved to a start another one left is listed by the server only when it is stored after that other in the record. Where several edited occurrences share that start, one of them stored after it is enough. An update that changes times stores them in an order that lists something at every start, where there is one. The stored order stays unless the new one lists something at more starts, and a new one can change which occurrence the calendar server lists at a shared start. The new one is made from its end, each time with the latest stored of those that may come next, or of all those left where none may. One may come next if it is still at the start the series gave it, or if no edited occurrence has that start, or one already placed after it has. There is no order that lists something at every start where two or more took each other's starts and no other edited occurrence starts at any of them: a change that would leave them so is refused, and for a series stored so elsewhere one comes from the stored record.

What this does not reach:

- An unedited occurrence hidden behind an edited one, where the repeat rule is one create could not make. It is missing from the listing, and reading, changing or deleting it is refused. A move that would hide one is refused.
- Two edited copies of one occurrence.
- Any hidden occurrence, an edited one included, in a series with extra dates, an exclusion rule or an occurrence edited together with every later one, or in one that stores a start this server cannot read. Reading, changing or deleting it is refused. One hidden on floating time at the clock the series gave it still has a row, which is the series' own, at the time the series gave it.
- An occurrence on floating time that hides another, in a series that is not on floating time and stores a start this server cannot read. Moving it to another moment or deleting it is refused, unless the one it hides is unedited and the repeat rule is one create could not make.
- An occurrence of a series on floating time that is given a time zone at the same clock. By the Cyrus source the calendar server lists the series' own occurrence beside it; this has not been measured. The listing would have both rows, the series' own at the wrong time, and reading, changing or deleting that occurrence would be refused.
- A window in which the calendar server lists nothing of the series, though a hidden occurrence is on then: one that goes on for more than 14 hours after the occurrence that hides it has ended, or one in a series changed elsewhere so that two edited occurrences took each other's starts, or are stored in the order the server does not list.

### Deleting one occurrence

`delete_calendar_event` with `occurrence` deletes **one** occurrence ([#146](https://github.com/JonathanGodley/fastmail-mcp/issues/146)). Pass the series id (or the row's `url`) as `eventId`, and as `occurrence` the row's `recurrenceId`, or the row's `start` for the series' first occurrence, whose row has none. An occurrence edited on its own is named by the start the series gave it, which is what its `recurrenceId` says. The value takes the spellings `create_calendar_event`'s `start` takes: a date-only value for an all-day series and only for one, a `Z` or offset instant, or a time with no `Z`/offset, read on the configured zone's clock, as the listing shows `recurrenceId` ([#257](https://github.com/JonathanGodley/fastmail-mcp/issues/257)); a clock that zone skips when daylight saving starts is refused rather than read forward onto the next occurrence. A floating series takes its own clock as the row shows it, with no `Z` or offset. The confirmation shows the excluded occurrence the same way, then the zone and the value the exclusion was written in: on an account configured for `Australia/Sydney`, `Excluded occurrence: 2027-03-17T07:00:00 (written in zone "Pacific/Auckland" as 2027-03-17T09:00:00)`. For an occurrence whose time the clocks skip that day, that value is the series' own time, earlier than the one shown.

The series gains one `EXDATE` in the master's own frame, at the start the series gave the occurrence. For a zoned series that is the master's zone and wall clock, for an all-day one `VALUE=DATE`, for a UTC one a `Z` instant and for a floating one a clock with no zone. The calendar server applies the first three ([measured](../fastmail-action-availability.md#exclusions)); the floating one is not measured, and the check after the write covers it. Deleting the first occurrence leaves `DTSTART` where it is, and a `COUNT` keeps its number, since it counts deleted occurrences too. An occurrence that had been edited on its own loses its block as well. That is what the web app stores ([measured](../fastmail-action-availability.md#editing-one-occurrence-of-a-series)). `SEQUENCE` and the timestamps are in [The number and the stamps](#the-number-and-the-stamps). A time zone definition only the removed block used goes. Everything else keeps its content and its place, except the order of the edited blocks.

**Removing an edited block, or [changing one occurrence](#changing-or-reading-one-occurrence)'s times, can change the order the edited blocks are stored in**, where that makes the calendar server list something at a start it would otherwise leave empty (see [Two occurrences at one start](#two-occurrences-at-one-start)). It then lists at least as many occurrences as in the old order. Where several share a start, though, it can list another of them than it did before, there and at other starts, and that is the one other calendar clients then show. The listings here still give every one that [can be worked out from the record](#two-occurrences-at-one-start), whichever the server lists.

**Another occurrence must be found first**, so that no series is left empty. This server asks the calendar server for the occurrences around this one, in widening steps, to about 8 years on either side, or 8 years times the interval on a yearly rule: 8 years is the longest gap between two 29 Februaries, around 2100. It does not look past the year 9999.

**The series is read before the write and after it**, in the calendar server's own expansion, around the occurrence, where it had been moved to, and around the nearest other one. After the write, what is listed there must be what was listed before without this occurrence, by the fields [an update compares](#changing-or-reading-one-occurrence), reminders included. An occurrence that was [hidden behind it](#two-occurrences-at-one-start) is expected. An answer that does not hold the series is not taken for the occurrence being gone: another one the server listed is then missing too, and where the only others are ones this server added from the record, that record, read again, must hold the occurrence as deleted. The write sends `If-Match` with the etag the lookup read, so a server that honours it refuses the write if the record changed in between; the write is not retried.

When the check fails, the earlier record is put back [as an update does it](#changing-or-reading-one-occurrence), and the call fails, saying so; it is not put back where the write [may have mailed the guests](#repeating-events-with-guests). That happens where the record's own time zone definition disagrees with this server's zone data, which puts the exclusion on another occurrence or on none. Otherwise the call returns with `previousICalendar`, and its first line says what happened instead of reporting a deletion:

- `Not removed:` the calendar server still lists the occurrence, and the record was not put back, or not shown to be. The exclusion may have removed a different one.
- `Not confirmed:` the check could not be made; or it found something else changed, and the record was not put back, or not shown to be; or the write got an error or no answer, and the series then reads neither as asked nor as it did before.

An error or a lost answer is judged [as an update's is](#changing-or-reading-one-occurrence).

The response, or any error raised once the write was sent, carries the whole record as it was before the write, raw, as `previousICalendar`, which keeps visible what the write took away. What an edited occurrence had of its own is only there, and the response says so. From it, `create_calendar_event` can make the occurrence again as a single event: the start, title, end (from the length), description and location can be read from the occurrence's own block where it had one, and otherwise from the series', with the excluded value as the start. It cannot carry the alarms, `X-` properties, `SEQUENCE` or anything else it has no parameter for, and the new event is not part of the series ([docs/conventions.md](../conventions.md), on what an echo can rebuild). It does not make the delete undoable: no tool here removes an exclusion, so the occurrence cannot be put back *into* the series.

Refused, with nothing deleted:

- `occurrence` on an event that does not repeat. It never falls back to deleting the whole event.
- The only occurrence left. `series: true` deletes the event.
- An occurrence with no other found as far as this server looks (above). The message gives the date it looked to, and does not say that this is the only one left: a rule can also match no date at all but the start.
- One already deleted: one a stored `EXDATE` excludes, compared by the instant or date it names.
- A value that is not an occurrence the calendar server lists for the series, unless the stored record shows it to be [hidden behind another](#two-occurrences-at-one-start).
- A date-only value against a timed series, or a timed one against an all-day series; and against a floating series, one with `Z` or an offset.
- An occurrence away from the series' own start time of day, which a `BYHOUR` rule can produce: this server only removes occurrences at that time. One the clocks skip is at the series' time: name it by the later time the listing shows. Also one in the second pass through an hour the clocks repeat, which an exclusion in the series' zone cannot name.
- An occurrence the server's expansion lists twice, as where a `BYHOUR` rule puts two at the moment a skipped hour ends, or one stored in two edited copies.
- A series whose organizer lines, attendees or stored `SEQUENCE` rule out [a change to one occurrence](#changing-or-reading-one-occurrence).
- A series that is not one master carrying the record's only `RRULE` (plus edited occurrences), or that has an `RDATE` or an `EXRULE`, a time zone this server cannot resolve, a start of its own that cannot be read (one on a day or at a time that does not exist included), or an edited occurrence whose `RECURRENCE-ID` cannot be read or carries `RANGE`. These are read over the whole record, except a time zone definition's own daylight rules.
- An edited occurrence whose own start [cannot be read](#changing-or-reading-one-occurrence).
- A record stored in a malformed form.

### The number and the stamps

After a write to one occurrence or to a whole series, every block of the record carries one `SEQUENCE`: the highest any block had, plus one where the change is one the web app raises it for ([measured](../fastmail-action-availability.md#sequence-numbers-on-a-series), except where the last column says otherwise).

| Change | `SEQUENCE` | |
| --- | --- | --- |
| Whole series: title, description, location, length, time, date, rule, guests, or the repeat taken off | raised | |
| Whole series: only reminders, only free/busy, or only those two | not raised | both together, and free/busy on a series with no edited occurrence, inferred; reminders there measured on a series with a guest |
| Making an event repeat | raised | |
| One occurrence and every later one, changed or deleted | raised on the original; a new series starts at the number the original had | |
| One occurrence, the first time any one occurrence of the series is changed (none is stored as edited or deleted) | raised, whatever the change | the rule is inferred from the cases measured |
| One occurrence not edited before, after that | not raised | measured for a title and for a start |
| One occurrence edited before: any field but reminders and free/busy | raised | measured for a title and for a location |
| One occurrence edited before: only reminders or free/busy | not raised | measured for reminders |
| One occurrence deleted, as the first change to any one | raised | |
| One occurrence deleted after that | not raised, or raised where that occurrence had been edited | |

A change is judged by its value, not by what the call names: the title an event already has, passed beside a new reminder, is a change of reminders. Where the series, or the one occurrence, already has every value passed, nothing is written and the response says so. An edited occurrence may still hold another value than the series. `timeZone` beside `start` or `end` alone only says how to read it, so an occurrence given the time it has in another zone stays in its own, which the response names.

A write that raises the number stamps every block with its own time (`DTSTAMP` and `LAST-MODIFIED`). One that does not raise it leaves the stamps as they are, and a new block takes the series' own, as in the web app.

### Changing or deleting a whole series

`series: true` on `update_calendar_event` or `delete_calendar_event` is for every occurrence, past and future ([#146](https://github.com/JonathanGodley/fastmail-mcp/issues/146)). What it mails is in [Repeating events with guests](#repeating-events-with-guests). For the web app's third choice, "This and all future occurrences", see [below](#changing-or-deleting-one-occurrence-and-every-later-one).

**What a change reaches.** It is written to the series and to each edited occurrence whose value was the series' old one, field by field; an edited occurrence with a value of its own keeps it. The occurrence's length counts as a field, so a new `end` reaches the edited occurrences that ran as long as the series did. An all-day occurrence of a timed series, or a timed one of an all-day series, keeps its own length; that is this server's choice, not measured in the web app. The response gives the series' length before and after, and how many edited occurrences keep their own. `SEQUENCE` and the timestamps are in [The number and the stamps](#the-number-and-the-stamps).

**`start` and `end` are the first occurrence's own new times**, which `get_calendar_event` shows on the bare id, on the configured zone's clock like any time. When `start` moves:

- Every exclusion, and the original start each edited occurrence is known by, moves by the same amount on the series' own clock, so a deleted occurrence stays deleted and an edited one stays attached. One named by either clock of an hour the clocks skip, the series' own or the later one it falls at, moves too. A whole day the clocks skip (30 December 2011 in Samoa) differs: an edited occurrence whose start and original start are stored by different dates, that day and the next, keeps its start, which the response does not say; and after a move to another date a deleted or edited one named by the later date no longer stands for an occurrence of the series, which it does say. An edited occurrence still at the series' time moves with it; one with a time of its own stays there, the second pass of a repeated hour included, as does an all-day one stored as [a time with no zone](#calendar-times-shown-on-your-clock).
- An end date in the rule that is not already the last second of its day becomes that. Where a series had ended partway through a day (as one split in the web app does), that can let in one more occurrence on that day. The response gives the end before and after, and how many occurrences the rule gives before and after where that changes. Where the end is stored in a form that cannot be placed on the series' clock (a time with no zone on a series that has one), the move is refused.
- A start in an hour the clocks skip is [stored as given](#making-a-repeating-event), so moving a series from 03:30 to 02:30 on such a morning changes every later occurrence and not the first. Where the stored start is a skipped one, the later time a read shows for it counts as unchanged; to make the series start at that later time, move it to another time first.
- Another date than the first occurrence's, on the clock of the series' own zone (UTC for a series stored in it, except where it is [made all-day](#making-a-series-all-day-or-timed)), is refused unless `moveSeriesTo: true` says it is meant. Then every occurrence moves by that many days, and [the rule follows](#moving-a-series-to-another-date). Without `series` and `start` it is refused.

**A new time, date, kind or rule may leave two occurrences on one start** ([#146](https://github.com/JonathanGodley/fastmail-mcp/issues/146)), as in the web app, and the response and the approval prompt say how many starts have more than one. Both occurrences are still listed and read: see [Two occurrences at one start](#two-occurrences-at-one-start).

The change is refused where that cannot be worked out:

- The rule is one create could not make and an edited occurrence has a start of its own, unless the call passes a `recurrenceRule` too.
- That start is in a time zone this server cannot resolve, or is too far on for the rule to be stepped to it. The error says to give that occurrence another start in Fastmail first.
- The record holds two edited copies of one occurrence and the calendar server would not show both.
- Two edited occurrences would have taken each other's starts, so that the calendar server would not list both.

#### Moving a series to another date

With `moveSeriesTo: true` the rule changes as in the Fastmail web app ([#146](https://github.com/JonathanGodley/fastmail-mcp/issues/146); [measured](../fastmail-action-availability.md#editing-a-whole-series)). The app offers a list of repeat options for the start's date, and a rule that is one of them keeps its place in the list for the new date:

| Rule before | Rule after |
|---|---|
| Daily, yearly, weekly with no weekday named, monthly on the day of the month | the same; it follows the start |
| Weekly on the app's second choice for the start: Monday, Wednesday and Friday for any of those three; Tuesday and Thursday; or Saturday and Sunday | the second choice for the new weekday |
| Weekly on Monday to Friday | the same, or plain weekly where the new start is a Saturday or Sunday |
| Weekly on any other set, one named weekday included | its days, and the new start's |
| Monthly on the 1st to 5th of a weekday | the new date's own, so a `2nd tuesday` moved to a fifth Friday is `5th friday` |
| Monthly on the last of a weekday | the last of the new weekday if the new date is its month's last, otherwise the day of the month |

A `recurrenceRule` in the same call is used as passed, and must include the new start. A rule create could not make (a week starting on another day than Monday, "the last weekday of the month") needs one, because its days cannot be moved with the start. `count` stays, and so does the day `until` is on.

The response and the approval prompt give the first start and the rule before and after, and say where the move does more than move the series:

- A deleted occurrence comes back where its exclusion, moved like everything else, no longer falls on a date the rule gives. The dates are the ones it was deleted from.
- An edited occurrence whose original start no longer falls on such a date is an extra one beside the rule's.
- The rule may give fewer occurrences up to an `until` that did not move, or, moved to an earlier date, more.
- A start after `until` is taken. The calendar server then lists no occurrence of the series but edited ones ([measured](../fastmail-action-availability.md#a-rule-that-ends-before-the-series-starts)). The bare id still reads the series, and Fastmail shows it once, on its first date; the response leaves that out where the first occurrence is deleted or edited to another start, which is not measured. Moving it to another date again needs a `recurrenceRule`, and for `notify` it has ended when its first occurrence has.

#### Putting a series in another time zone

`timeZone` beside both `start` and `end`, given as clock times in the new zone, puts the whole series there ([#146](https://github.com/JonathanGodley/fastmail-mcp/issues/146)), as the web app does ([measured](../fastmail-action-availability.md#editing-a-whole-series)); with only one of them it still says only how to read it. A floating series is given a zone the same way.

- Every occurrence, exclusion and original start keeps its clock time, now in the new zone, moved by whatever the same call changes of the time or date. So 9:00 in Sydney becomes 9:00 in New York.
- An edited occurrence with a time of its own in the old zone keeps that clock time in the new one. One with a time of its own in a third zone, or in UTC, keeps its start and its zone. One still at the series' own moment goes with the series, whatever zone its start is stored in.
- The day `until` is on stays, and it becomes the last second of that day in the new zone.
- The start is on another date, and needs `moveSeriesTo`, only where its clock in the new zone is on another date than its clock in the old one.
- The response and the approval prompt give the old and the new zone, the first start before and after, a changed `until`, each edited occurrence that starts at another time than it did, with its new start on the configured clock, and how many keep a start in a third zone.

Refused: a series stored in UTC, and a timed series with an all-day edited occurrence, neither of which the web app can make; a rule that sets its own times of day; and a change after which [shared starts cannot be worked out](#changing-or-deleting-a-whole-series). An update cannot take the zone off a series.

#### Making a series all-day or timed

A `start` that is a date makes a timed series all-day, and a `start` with a time makes an all-day series timed ([#146](https://github.com/JonathanGodley/fastmail-mcp/issues/146)), as the web app does ([measured](../fastmail-action-availability.md#editing-a-whole-series)). `end` alone in the other form is refused. Another date still needs `moveSeriesTo`, and [the rule follows](#moving-a-series-to-another-date).

| | Made all-day | Made timed |
|---|---|---|
| Zone | none | `timeZone`, or the configured zone |
| Length, with no `end` | one day | one hour |
| Free/busy, unless passed or cleared | free | busy |
| `until` | the same date (for a series stored in UTC, see below) | the last second of the same date |
| Deleted occurrences | stay deleted | stay deleted |
| Edited occurrence with neither a start nor a length of its own | follows the series | follows the series |
| Edited occurrence with a start of its own | keeps its date and clock time, in its own zone or, if it was stored in UTC, as `list_calendar_events` shows them, as [a time with no zone](#calendar-times-shown-on-your-clock) that reads as all-day | starts at midnight on its own date, or, if it was stored as a time with no zone, at that time |
| Edited occurrence with only a length of its own | keeps it, stored as midnight with no zone | keeps it, and starts at the series' new time, or at midnight if it was stored as a time with no zone |

Making a series all-day and then timed again gives an edited occurrence with a start of its own its clock time back, in the series' new zone and not in one of its own. One with only a length of its own starts at midnight afterwards.

A series stored in UTC is made all-day from the date `list_calendar_events` shows its first occurrence on (`get_calendar_event` shows [the series' start in UTC](#calendar-times-shown-on-your-clock)), so `moveSeriesTo` is needed for another date than that one, and the error gives the date that needs none. Where it is not the date in UTC, a weekly rule's named days move with it.

A floating series is made all-day on the dates of its own clock, so no occurrence its rule gives goes to a neighbouring day ([#327](https://github.com/JonathanGodley/fastmail-mcp/issues/327)). What is stored is what the web app stores, edited occurrences included ([measured](../fastmail-action-availability.md#floating-time)); a deleted one was not measured.

The rule stays the series' own, and no one all-day rule follows daylight saving. In a series listed close to midnight, an occurrence in the part of the year when the clocks differ from the first occurrence's can therefore go to the day beside the one it was listed on. The response and the approval prompt say how many do, with the listed and the new date of the first 20, and say `At least` where there are more than could be counted, as in a series with no end; for a rule create could not make they cannot tell. With `recurrenceRule` in the same call they tell of the ones the new rule gives. A deleted or edited occurrence goes with the one of the rule it stands for. Where any occurrence changes its date so, `until` becomes the new date of the last one, which keeps their number.

These are refused without a `recurrenceRule`: a monthly or yearly rule that names a weekday, or whose date is after the 28th or in another month, and a rule that names several days and skips weeks.

**Reminders are replaced on every occurrence**, edited ones included, because a reminder for one kind of event cannot stand on the other. With no `reminders` in the call, every occurrence follows the calendar's defaults for the new kind, except that one kept as a time with no zone in an all-day series has the timed ones ([measured](../fastmail-action-availability.md#floating-time) in the web app; for this server's write, read from the Cyrus source); with a list, in the new kind's form, every occurrence gets that list. `replaceReminders` is not needed, and an entry shown as `unsupported` cannot be kept, so passing one is refused. The response names the reminders replaced and returns them as stored, as `removedReminders`.

The response also gives the first start and the length before and after, the free/busy where the call did not say it, the edited occurrences that now start at midnight, on the series' new clock, and those that are now on another date than `list_calendar_events` showed. The approval prompt says first that every occurrence becomes all-day or timed, and gives each edited occurrence's new start.

Refused: a series with an edited occurrence already of the kind asked for, which the web app cannot make; a deleted occurrence stored at another time of day than the series'; and a change after which [shared starts cannot be worked out](#changing-or-deleting-a-whole-series).

**`recurrenceRule`** replaces the whole repeat rule, and takes what [create takes](#making-a-repeating-event), checked against the start the series is left with. Deleted and edited occurrences stay as stored, so an edited one on a date the new rule leaves out still shows; one moved to a start the new rule gives [shares it](#two-occurrences-at-one-start). The rule a read shows, passed back in a call that does not also move the times or change the time zone, is no change, even where this server would store it differently; beside such a change it is taken as a new rule. A series whose stored rule create could not make can still be changed in every field except its times where the rule sets times of day of its own.

**`clearFields: ["recurrenceRule"]`** with `series: true` stops the event repeating. One event is left, at the first occurrence's start, which stays as stored where it cannot be read; every other occurrence, exclusion and edited occurrence goes. The response counts what was dropped and returns the record from before, raw, as `previousICalendar`. The event left is the series' own first occurrence, as the web app leaves it ([measured](../fastmail-action-availability.md#editing-a-whole-series)): one that had been deleted comes back, and one that had been edited loses the edit. The response says so, and says when an exclusion or edited occurrence that cannot be read leaves that unknown.

Everything else in the same call applies to that one event, by the rules of an event that does not repeat: `start` may be on another date with no `moveSeriesTo`, `timeZone` with both times puts it in another zone, and it can change between all-day and timed (not together with `reminders`). Its stored start and end stay as they are where the call passes no times. What the web app does with such changes in one save is not measured.

**`recurrenceRule` on an event that does not repeat**, with neither `series` nor `occurrence`, makes it repeat, under create's rules for a repeating event's times. An event stored in UTC needs a new `start` or `end` in the same call, which gives both a time zone. One stored at a start daylight saving skips, with an end not after the time it really falls, needs a new `end`, as does one whose stored end or length [cannot be read](#how-a-repeating-events-length-is-stored). Its end becomes [a length](#how-a-repeating-events-length-is-stored). An event that carries an exclusion rule (`EXRULE`) is refused. `participants` in the same call gives it guests.

**Deleting** with `series: true` removes the record. The response returns it whole, raw, as `previousICalendar`. `create_calendar_event` can make a series again from its start, end, title, description, location and repeat rule, without the deleted and edited occurrences and anything else it has no parameter for; where create would refuse the rule or the times (no end, for one), the approval prompt and the response say so.

Refused, with nothing written:

- A series whose organizer lines or attendees, or on an update its stored `SEQUENCE`, rule out [a change to one occurrence](#changing-or-reading-one-occurrence).
- A series that is not one master carrying the record's only `RRULE` (plus edited occurrences), or that has an `RDATE`, an `EXRULE` or an edited occurrence stored with `RANGE=THISANDFUTURE`.
- A new time with `Z` or an offset on a floating series.
- A new start where the rule sets its own times of day (`BYHOUR` and the like, or a rule finer than daily) or cannot be read, or where an exclusion or an edited occurrence's original start cannot be moved with it.
- A new time or rule where the stored start cannot be read, one on a day or at a time that does not exist (month 13, 25:00) included; and a new start, end or rule where [the stored end or length cannot be read](#how-a-repeating-events-length-is-stored), unless the call gives `start` and `end`, or a `start` alone that makes a timed series all-day or the reverse. Beside an edited occurrence whose own end or length cannot be read, a new time zone, a switch between all-day and timed, and a new start that moves that occurrence too are refused: change that occurrence first, passing both `start` and `end`. A new length leaves such an occurrence as it is stored, and is refused only where the series' own end or length cannot be read either. Beside an edited occurrence whose own start [cannot be read](#changing-or-reading-one-occurrence), a new start, time zone or rule and a switch between all-day and timed are refused. So is a new length where that occurrence has the series' length and is all-day or timed as the series is, or where its start names a time zone but is not a time. The last kind listed there, any other time with no time zone, stops none of these by itself. A switch between all-day and timed is also refused beside an edited occurrence where the first occurrence changed would end after the year 9999, or where the edited one does.
- A new start or end in the hours [a new series](#making-a-repeating-event) cannot have them, and a series too long for a time zone definition.

The write sends `If-Match` with the etag the lookup read, so a server that honours it refuses the write if the record changed in between.

**After the write the record is read back, and what it holds decides the outcome**, whatever the server answered:

- The change is there, or the deleted record is gone: success, even where the answer was a 5xx or was lost.
- The record is as it was, or a deleted one is still there, changed or not: an error, even where the answer was a success. The write may still land, and the error says so. A write the server refused (a 4xx) is an error without the read, unless it was sent with mail on: one sent twice on its way can be stored, and mailed, the first time.
- Anything else, a read that failed or did not return this record included: the result starts `Not confirmed:`.

The error and the `Not confirmed:` result both carry `previousICalendar`, the whole record from before, in a second content item. The comparison covers each block's times, title, description, location, free/busy, exclusions, extra dates, rules, organizer, attendees and reminders (but for the default alarms the server supplies). A reminder this server cannot write is compared by its whole stored text, but for its id and its being dismissed, so one that came back with, say, another recipient does not count as stored ([what the server keeps of one](../fastmail-action-availability.md#a-reminders-lines-as-stored-and-as-listed)). Neither `SEQUENCE` nor a timestamp counts. An update of a series is never undone.

Single (non-repeating) events are unaffected.

### Changing or deleting one occurrence and every later one

`fromOccurrence` on `update_calendar_event` or `delete_calendar_event` is the web app's "This and all future occurrences" ([measured](../fastmail-action-availability.md#this-and-all-future-occurrences), [#146](https://github.com/JonathanGodley/fastmail-mcp/issues/146)). Pass the row's `recurrenceId`, spelled as for [`occurrence`](#deleting-one-occurrence). What it mails is in [Repeating events with guests](#repeating-events-with-guests).

**A change makes two series of one.** The original ends before that occurrence, and the later occurrences become a new series with an id of its own, which has the change. A delete only ends the original. Which side a deleted or edited occurrence is on goes by the start the series gave it: one from before the cut that was moved past it stays with the original, and one from after it goes to the new series, or with the delete.

**Where the original ends:**

| The rule | The original's new end |
|---|---|
| no end | the day before that occurrence, at its clock time; for an all-day series, that day |
| a number of occurrences | the number before that occurrence, deleted ones counted |
| an end date | the start the series gave the occurrence before it; as for no end where that one is deleted |

The new series keeps an end date, or has the number of occurrences that were left. It starts at that occurrence, or where `start` puts it.

**What an update takes.** Every field. The change is made to the series from there on: `start` and `end` are the times the series is to have at that occurrence, and the later ones follow as in [a change of the whole series](#changing-or-deleting-a-whole-series): to another date (`moveSeriesTo` is not needed, and is refused), into another time zone, or to all-day or timed. A `recurrenceRule` that says what the stored one does keeps the occurrences left; a new one counts from the new series' start. Where the series already has every value passed, nothing is written and the response says so, whatever an edited occurrence has. (The web app writes the two series even then.)

**An occurrence edited on its own keeps what it has of its own**, the one named included, and goes along as an edited occurrence of the new series, as [in the web app](../fastmail-action-availability.md#this-and-all-future-occurrences). With the one named renamed and moved to 14:00, a new title and time from there on reach the later ones, and that one keeps its title and its 14:00. The response names what it keeps of the values passed, and the `occurrence` that changes it on the new event id. A new time zone gives an own start in the old one the same clock time in the new one, and a switch to all-day or timed gives it that form. Where that leaves the one named with a start or a length that is neither what it had nor the series', the response says what it now has.

**A `start` early enough puts the new series on dates the original still has.** That is taken, as in the web app, and the original still ends by the occurrence named, not by the new start. The response names every date on which both series then have an occurrence (the first 20, and how many more). It does so after any change, so a date they share because an earlier occurrence had been moved onto it is named too.

**What is stored.** Each block of the original names the new series in a `RELATED-TO` line of type `NEXT`, and each block of the new one names the first series of the chain in one of type `FIRST`, as the web app writes them. A delete writes the `NEXT` too, under an id no record has. A series on the calendar's default reminders stays on them on both sides.

**The response** gives the new series' event id, where the original now ends, and how many edited and deleted occurrences went along. A delete says where the series ends and how many went, and returns the whole record from before as `previousICalendar` in a second content item. The later occurrences come back with `series: true` and the old `recurrenceRule` (after a change, delete the new series too), though not the ones edited or deleted among them.

**Refused, with nothing written:**

- the first occurrence, or one with none left before it (use `series: true`), and the last one the rule gives (use `occurrence`; the error says so where a delete would not take it, for want of another occurrence near enough);
- `recurrenceRule` in `clearFields`: to end the series there, delete with `fromOccurrence`;
- a series someone else organises;
- a rule `create_calendar_event` could not make, since the occurrences before the cut cannot then be worked out;
- a deleted or edited occurrence stored in a form that cannot be placed before or after the cut;
- a change that leaves the first occurrence of the new series ending after the year 9999: pass an earlier `start`, or both `start` and `end`;
- what [a change of the whole series](#changing-or-deleting-a-whole-series) refuses.

**When a change lands only in part.** The new series is written first and read back, and the original is ended only after that, so the later occurrences are never missing from both. What the caller is told:

| What happened | The result |
|---|---|
| The new series was refused, and a read shows no record at its id | an error starting `Nothing was changed` |
| The new series was stored otherwise than sent | it is removed again: the same error. If the removal could not be shown, `Not confirmed:` with the new id |
| The new series could not be shown to be stored, or not to be | the original is not touched. If the next read finds the new series and it can then be shown removed, the same error. Otherwise `Not confirmed:` with the new id to look for |
| Ending the original was refused, and a read shows it as it was | the new series is removed again: the same error. If the removal could not be shown, `Not as asked:` with both ids, how to find out whether the new series is still there, and how to finish or go back if it is |
| Anything else that does not show the original ended: it was changed in between, it could not be read, or it read as it was after an answer that was not a refusal | `Not confirmed:` with both ids. The new series is left, because the original may have ended or may still end |

Where the change [may have mailed the guests](#repeating-events-with-guests), the new series is never removed: the second and third rows then give `Not confirmed:`, and the fourth `Not as asked:`.

A write the server refused that a read shows stored all the same counts as stored. Each of those results and errors carries `previousICalendar`. A delete is one write and is judged as [a write to a whole series](#changing-or-deleting-a-whole-series) is.

## Calendar known limitations

- **Recurring events, on read**: `list_calendar_events` always expands recurrences, while `get_calendar_event` returns the series master at its original date. How rows are windowed, and the cases that put a row outside the window or keep one out of it, are in the `list_calendar_events` and `get_calendar_event` entries in [tools.md](tools.md#calendar-tools).
- **Recurring events, on write**: a series someone else organises can be answered or deleted, or have its free/busy and reminders changed, for one occurrence or all of them, and nothing else (see [Repeating invitations](#repeating-invitations)). For other limits see [Making a repeating event](#making-a-repeating-event) and [Repeating events: one occurrence at a time](#repeating-events-one-occurrence-at-a-time) above.
- **Reminders**: not shown on `list_calendar_events` rows, and settable on a repeating event only when it is created, or through `update_calendar_event` with `occurrence`, `fromOccurrence` or `series` — see [Reminders](#reminders).
- **Attendee parameters**: RSVP, ROLE, CUTYPE and other attendee parameters are parsed on read but not settable on create/update — only `email` and `name` are accepted. A new attendee is stored with `RSVP=TRUE;PARTSTAT=NEEDS-ACTION`, as the web app stores one ([measured](../fastmail-action-availability.md#a-series-with-guests)).
