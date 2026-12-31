# Tasks reference

The Fastmail web app has no screen for tasks, but the server stores them over CalDAV. This file is the record the [task tools](tools.md#task-tools) write and expect, for anyone building another app that writes the same lists. It names the stored iCalendar properties ([RFC 5545](https://www.rfc-editor.org/rfc/rfc5545.html)); the tools use their own names.

What the server does with these records was measured: see [The platform: what a task collection declares](../fastmail-action-availability.md#the-platform-what-a-task-collection-declares).

## A task list

A task list is a calendar collection whose `supported-calendar-component-set` includes `VTODO`. `create_task_list` makes one that declares `VTODO` alone. A collection that declares both `VTODO` and `VEVENT` is offered by the task tools and the calendar tools; one that declares `VTODO` alone, by the task tools only; one that declares no set, by the calendar tools only.

The tools find a list by its display name as well as its URL, so give each list a name no other calendar or list has.

## A task

One record (`.ics` resource) holds one task, as one `VTODO` with a `UID` of its own. There are three kinds:

| Kind | `DTSTART` and `DUE` |
|---|---|
| Due at a time | Both present, with the same clock time and the same `TZID` |
| Due on a date | Both present, with the same `VALUE=DATE` date |
| Undated, such as a shopping item | Neither present |

A weekly task due at a time, open:

```
BEGIN:VCALENDAR
VERSION:2.0
PRODID:-//fastmail-mcp//CalDAV//EN
BEGIN:VTIMEZONE
TZID:Australia/Sydney
...
END:VTIMEZONE
BEGIN:VTODO
UID:example-1
DTSTAMP:20360120T010203Z
LAST-MODIFIED:20360120T010203Z
SEQUENCE:0
SUMMARY:Put the bins out
DESCRIPTION:Green\, one
DTSTART;TZID=Australia/Sydney:20360121T190000
DUE;TZID=Australia/Sydney:20360121T190000
RRULE:FREQ=WEEKLY
STATUS:NEEDS-ACTION
END:VTODO
END:VCALENDAR
```

- **`DTSTART` equals `DUE`.** A task has one time, and a repeat rule needs a `DTSTART`. RFC 5545 says a `DUE` is later than its `DTSTART`; Fastmail stores an equal pair as sent.
- **A time is always in a named zone**, an IANA name in `TZID`, with that zone's `VTIMEZONE` in the same record. The server adds none itself. A clock time that daylight saving skips is stored as given.
- **`SUMMARY` is the title and `DESCRIPTION` the notes.** The tools take up to 64 KB of each.
- **No alarm is written.** An app that alerts goes by `DUE`. An alarm another app stored is left as it is.

### Open and done

| State | `STATUS` | `COMPLETED` | `PERCENT-COMPLETE` |
|---|---|---|---|
| Open | `NEEDS-ACTION` | absent | absent |
| Done | `COMPLETED` | when it was done, in UTC (`20360121T093000Z`) | `100` |

`STATUS` is always written. There is no other state.

### Repeat rules

A task that repeats is due at a time or on a date, and has one `RRULE` with these parts and no others:

- `FREQ`: `DAILY`, `WEEKLY`, `MONTHLY` or `YEARLY`.
- `INTERVAL`, optional.
- `BYDAY`, optional. With `WEEKLY`, plain weekdays (`MO,TH`). With `MONTHLY`, one weekday of the month, `1` to `5` or `-1` for the last (`3MO`). It must include the day the task is due on.
- `COUNT` or `UNTIL`, optional, never both.

`UNTIL` is always a UTC date-time. For a task due at a time it is the last moment the task can fall due, so a rule that runs through a whole day ends at the last second of that day in the task's zone. For a task due on a date it is midnight UTC on the last date (`UNTIL=20360304T000000Z`), not a bare date.

There is no `EXDATE`, `RDATE` or `EXRULE`, and no second block with a `RECURRENCE-ID`.

## What a write does

- A new task has `SEQUENCE:0`. Every later write raises `SEQUENCE` by one and sets `DTSTAMP` and `LAST-MODIFIED` to now. Ticking counts as a write.
- A write changes what it is about and leaves everything else in the record as stored, properties the tools do not know included.
- A write that sets or moves a time, or sets a repeat rule on a task due at a time, also writes the `VTIMEZONE` of its zone, since the definition has to reach as far as the rule does. A definition that a change leaves unused is taken out.
- A new task is sent with `If-None-Match: *`. A change, a tick or a delete is sent with `If-Match` on the ETag read, so it is refused if the task has changed since.

## Ticking

- **A task that does not repeat** takes the done form. Unticking writes the open form back.
- **A repeating task moves on and stays open.** `DTSTART` and `DUE` become the next occurrence that has not passed: later than now for a task due at a time; today or later, in the configured zone, for one due on a date. It is always at least one occurrence on from the stored one, so a task ticked early moves one step. The clock time in the zone stays the same, even on a date where daylight saving skips it.
- **A rule with a `COUNT`** has it lowered by the number of occurrences passed. `UNTIL` stays as it is.
- **When the rule has no such occurrence left**, the task takes the done form with its dates and rule unchanged; unticking it then opens it at those dates. A rule with no end never gets there. Where this server cannot follow a rule far enough to find the next occurrence, the tick is refused and nothing is written.
- **The occurrence done is not recorded**: no list of past completions is kept.

## A task in another shape

The tools list and delete any task. They tick and edit only one in the form above; for any other, `list_tasks` says what is different in `outOfShape`. A task is out of shape when:

- its record also holds a calendar event (a `VEVENT`), which `delete_task` deletes with it;
- its record holds more than one `VTODO`, or states `DUE`, `DTSTART`, `RRULE`, `STATUS`, `COMPLETED` or `PERCENT-COMPLETE` twice;
- it has only one of `DTSTART` and `DUE`, or the two differ in time or in zone;
- its due is not a real date or time, is in UTC (a `Z`), or is a time with no zone;
- its `DUE` or `DTSTART` is marked as a date (`VALUE=DATE`) but holds a time, or is marked as a time (`VALUE=DATE-TIME`) but holds a date;
- its zone is not one this server can resolve, such as a Windows zone name;
- it repeats with no due, or by a rule that cannot be read or is not one of those above;
- its rule ends before the due, or runs past the year 9999 or for more than 36600 days (about 100 years) from it. Write a rule that never ends with no `COUNT` or `UNTIL`, not with an end far ahead;
- it has excluded or extra dates (`EXDATE`, `RDATE`, `EXRULE`), or it is one changed occurrence stored by itself (a `RECURRENCE-ID`);
- it has no `STATUS`, or one other than the two above. RFC 5545 allows a task with none, so another app has to write it;
- it is open but has `COMPLETED` or `PERCENT-COMPLETE`, or is done without a `COMPLETED` in UTC and a `PERCENT-COMPLETE` of `100`.

A missing `VTIMEZONE` does not count, nor does any property not named here. A record is `unreadable` instead when its blocks are not properly closed, when a `BEGIN` or `END` line is folded, when it holds no `VTODO`, or when the server sent no contents for it.

One limit: a zone spelled as an abbreviation (`EST`) or an offset can be ticked and edited where this server can resolve it, but `create_task` refuses that spelling as a `timeZone`, so it cannot make the same task again. Write a name such as `America/New_York`.
