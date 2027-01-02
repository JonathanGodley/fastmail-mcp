// Shared by the task-record-*.test.ts files. Test-only, and in src/testing/ for the
// reasons given in mock-calls.ts.

import assert from 'node:assert/strict';
import { buildTask, readTask } from '../task-record.js';
import type { NewTask, TaskClock, TaskRow } from '../task-record.js';

export const SYDNEY = 'Australia/Sydney';
export const CLOCK: TaskClock = { now: Date.UTC(2036, 0, 20, 1, 2, 3, 987), configuredZone: SYDNEY };
export const STAMP = '20360120T010203Z';

// ---- Records written out as they are stored ----

/** Sydney's definition; `until` its last instant, none for a rule with no end. */
export const sydney = (until?: string) => [
  'BEGIN:VTIMEZONE', 'TZID:Australia/Sydney', 'X-LIC-LOCATION:Australia/Sydney', ...(until ? [`TZUNTIL:${until}`] : []),
  'BEGIN:STANDARD', 'TZNAME:AEST', 'TZOFFSETFROM:+1100', 'TZOFFSETTO:+1000', 'DTSTART:20080406T030000', 'RRULE:FREQ=YEARLY;BYMONTH=4;BYDAY=1SU', 'END:STANDARD',
  'BEGIN:DAYLIGHT', 'TZNAME:AEDT', 'TZOFFSETFROM:+1000', 'TZOFFSETTO:+1100', 'DTSTART:20081005T020000', 'RRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=1SU', 'END:DAYLIGHT',
  'END:VTIMEZONE',
];
export const record = (body: string[], zone: string[] = []) => [
  'BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//fastmail-mcp//CalDAV//EN', ...zone, 'BEGIN:VTODO', ...body, 'END:VTODO', 'END:VCALENDAR', '',
].join('\r\n');
export const HEAD = ['UID:task-1', 'DTSTAMP:20360101T000000Z', 'LAST-MODIFIED:20360101T000000Z', 'SEQUENCE:0', 'SUMMARY:Water the plants'];
/** `HEAD` once a write has been made at `stamp`. */
export const written = (stamp = STAMP, title = 'Water the plants', sequence = 1) => ['UID:task-1', `DTSTAMP:${stamp}`, `LAST-MODIFIED:${stamp}`, `SEQUENCE:${sequence}`, `SUMMARY:${title}`];
export const both = (value: string) => [`DTSTART${value}`, `DUE${value}`];
export const inSydney = (value: string) => both(`;TZID=Australia/Sydney:${value}`);
export const onDate = (value: string) => both(`;VALUE=DATE:${value}`);
export const OPEN = ['STATUS:NEEDS-ACTION'];
export const DONE = ['STATUS:COMPLETED', 'COMPLETED:20360110T030000Z', 'PERCENT-COMPLETE:100'];

export const T9 = '20360205T090000';
export const TIMED = record([...HEAD, ...inSydney(T9), ...OPEN], sydney('20360204T220000Z'));
export const DATED = record([...HEAD, ...onDate('20360205'), ...OPEN]);
export const UNDATED = record([...HEAD, ...OPEN]);
export const WEEKLY = record([...HEAD, ...inSydney(T9), 'RRULE:FREQ=WEEKLY', ...OPEN], sydney());

export const build = (task: Partial<NewTask>, clock = CLOCK) => buildTask({ title: 'Water the plants', ...task }, 'task-1', clock);
export const rowOf = (data: string): TaskRow => {
  const read = readTask(data);
  assert.equal(read.kind, 'task');
  return (read as { row: TaskRow }).row;
};
export const messageOf = (run: () => unknown): string => {
  try { run(); } catch (err) {
    assert.equal((err as Error).name, 'InvalidInputError');
    return (err as Error).message;
  }
  return assert.fail('nothing was refused');
};
